"""
Motor de cálculo del modelo PEF (réplica en Python del Excel PEF_011_12.xlsx).

Replica, fórmula por fórmula, las hojas INPUTS, CAPEX, OPEX, FLUJO, IMPUESTOS,
AMORTIZACIONES y PRESTAMO. Todo está vectorizado con numpy: cada serie anual es
una matriz de (N escenarios x 20 años), así que la misma función sirve para:
  - el caso base (N = 1), y
  - la simulación de Monte Carlo (N = miles de escenarios a la vez).

Uso básico:
    from modelo import leer_excel, calcular
    p = leer_excel("PEF_011_12.xlsx")
    r = calcular(p)                       # caso base
    r = calcular(p, tarifa=6000)          # cambiando supuestos
    r = calcular(p, n=5000, crecimiento=np.random.normal(0.03, 0.01, 5000))  # vectores
"""
from __future__ import annotations

import copy
from dataclasses import dataclass, field

import numpy as np
import openpyxl

ANIOS = 20


# ----------------------------------------------------------------------------
# Lectura de supuestos desde el Excel
# ----------------------------------------------------------------------------
@dataclass
class Parametros:
    anio_inicio: int = 2027
    # INPUTS (montos con IVA, por año 1..20)
    obras: np.ndarray = field(default_factory=lambda: np.zeros(ANIOS))          # INPUTS fila 7
    repav: np.ndarray = field(default_factory=lambda: np.zeros(ANIOS))          # INPUTS fila 11
    explotacion: np.ndarray = field(default_factory=lambda: np.zeros(ANIOS))    # INPUTS fila 16
    cym: np.ndarray = field(default_factory=lambda: np.zeros(ANIOS))            # INPUTS fila 20
    atencion: np.ndarray = field(default_factory=lambda: np.zeros(ANIOS))       # INPUTS fila 24
    administracion: np.ndarray = field(default_factory=lambda: np.zeros(ANIOS)) # INPUTS fila 28
    # HIPOTESIS (factores por año)
    h_peajes: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_peajes_nuevos: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_otros: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_cym: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_atencion: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_admin: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_explotacion: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_obras_pv: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_obras_ob: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    h_repav: np.ndarray = field(default_factory=lambda: np.ones(ANIOS))
    # CONTROL
    escenario_plazo: int = 2            # 1 = 15 años, 2 = 20 años
    uteq: float = 6_200_000.0           # Tránsitos (UTEQUIS base 2026)
    uteq_adic: float = 0.0
    tarifa: float = 5357.41
    sens_obras: float = 0.0
    sens_repav: float = 0.0
    sens_cym: float = 0.0
    sens_atencion: float = 0.0
    sens_admin: float = 0.0
    sens_explotacion: float = 0.0
    crecimiento: float = 0.03
    np_anio2: float = 1.0
    np_anio3: float = 1.0
    np_anio4: float = 1.0
    np_anio5: float = 1.0
    iibb: float = 0.025
    ganancias: float = 0.35
    deb_cred: float = 0.012
    iva: float = 0.21
    iva_cym: float = 0.15
    iva_atencion: float = 0.08
    iva_admin: float = 0.057
    iva_explotacion: float = 0.18
    iva_capex: float = 0.21
    sellos: float = 0.012
    municipales: float = 0.005
    pct_inv_gasto: float = 1.0
    pct_ded_intereses: float = 0.3
    tasa_descuento: float = 0.10
    pct_deuda: float = 0.10
    tna: float = 0.02
    n_cuotas: int = 6
    sistema: int = 1                    # 1 = Francés, 2 = Alemán
    gracia: str = "si"
    gastos_admin_prestamo: float = 0.01
    variante_amort: int = 1             # 1 = Obras 20/Rep 5, 2 = 5/5, 3 = instantánea
    # Garantías (CONTROL E36:G56)
    gar_f39: float = 0.0
    gar_f40: float = 0.0
    gar_f41: float = 0.0
    gar_g39: float = 0.01
    gar_g40: float = 0.01
    cau_g50: float = 0.01
    cau_g51: float = 0.01

    def copia(self) -> "Parametros":
        return copy.deepcopy(self)


def _num(v, defecto=0.0):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else defecto


def leer_excel(ruta) -> Parametros:
    """Lee los supuestos del Excel (acepta ruta o archivo subido)."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    I, C, H = wb["INPUTS"], wb["CONTROL"], wb["HIPOTESIS"]
    P = wb["PRESTAMO "] if "PRESTAMO " in wb.sheetnames else wb["PRESTAMO"]

    def fila_inputs(r0):  # fila base x factor x factor (columnas B..U)
        return np.array([
            _num(I.cell(r0, c).value) * _num(I.cell(r0 + 1, c).value, 1) * _num(I.cell(r0 + 2, c).value, 1)
            for c in range(2, 22)
        ])

    def fila_hip(r):
        return np.array([_num(H.cell(r, c).value, 1.0) for c in range(3, 23)])

    p = Parametros()
    inicio = C["C15"].value
    p.anio_inicio = inicio.year if hasattr(inicio, "year") else 2027
    p.obras, p.repav = fila_inputs(4), fila_inputs(8)
    p.explotacion, p.cym = fila_inputs(13), fila_inputs(17)
    p.atencion, p.administracion = fila_inputs(21), fila_inputs(25)

    p.h_peajes, p.h_peajes_nuevos, p.h_otros = fila_hip(18), fila_hip(19), fila_hip(20)
    p.h_cym, p.h_atencion, p.h_admin, p.h_explotacion = fila_hip(24), fila_hip(25), fila_hip(26), fila_hip(27)
    p.h_obras_pv, p.h_obras_ob, p.h_repav = fila_hip(31), fila_hip(32), fila_hip(33)

    g = lambda ref, d=0.0: _num(C[ref].value, d)
    p.escenario_plazo = int(g("C12", 2))
    p.uteq, p.uteq_adic, p.tarifa = g("C20"), g("C21"), g("C24")
    p.sens_obras, p.sens_repav = g("C29"), g("C30")
    p.sens_cym, p.sens_atencion, p.sens_admin, p.sens_explotacion = g("C32"), g("C33"), g("C34"), g("C35")
    p.crecimiento = g("C36")
    p.np_anio2, p.np_anio3, p.np_anio4, p.np_anio5 = g("C37", 1), g("C38", 1), g("C39", 1), g("C40", 1)
    p.iibb, p.ganancias, p.deb_cred, p.iva = g("C43"), g("C44"), g("C45"), g("C46")
    p.iva_cym, p.iva_atencion, p.iva_admin, p.iva_explotacion = g("C48"), g("C49"), g("C50"), g("C51")
    p.iva_capex, p.sellos, p.municipales = g("C52"), g("C53"), g("C54")
    p.pct_inv_gasto, p.pct_ded_intereses = g("C55", 1), g("C56")
    p.tasa_descuento, p.pct_deuda, p.tna = g("G21"), g("G25"), g("G26")
    p.n_cuotas, p.sistema = int(g("G28", 6)), int(g("G29", 1))
    p.gracia = str(C["G32"].value or "si").strip()
    p.gastos_admin_prestamo = _num(P["C10"].value, 0.01)
    p.variante_amort = int(g("L16", 1))
    p.gar_f39, p.gar_f40, p.gar_f41 = g("F39"), g("F40"), g("F41")
    p.gar_g39, p.gar_g40 = g("G39"), g("G40")
    p.cau_g50, p.cau_g51 = g("G50"), g("G51")
    return p


# ----------------------------------------------------------------------------
# Funciones financieras vectorizadas (equivalentes a Excel)
# ----------------------------------------------------------------------------
def npv_excel(tasa, flujos):
    """VNA de Excel: el primer flujo se descuenta un período. flujos: (N, T)."""
    t = np.arange(1, flujos.shape[1] + 1)
    return (flujos / (1 + np.asarray(tasa).reshape(-1, 1)) ** t).sum(axis=1)


def irr_vec(flujos, guess=0.1):
    """TIR vectorizada (Newton desde 10 % como Excel, con respaldo por bisección)."""
    f = np.atleast_2d(flujos).astype(float)
    n, T = f.shape
    t = np.arange(T)
    r = np.full(n, guess)
    with np.errstate(all="ignore"):
        r = _newton(f, r, t)
    r = np.where(np.isfinite(r), r, np.nan)
    return _irr_fin(f, r, t)


def _newton(f, r, t):
    for _ in range(100):
        d = (1 + r)[:, None] ** t
        v = (f / d).sum(1)
        dv = (-t * f / (d * (1 + r)[:, None])).sum(1)
        paso = np.where(dv != 0, v / np.where(dv == 0, 1, dv), 0)
        r_new = r - paso
        r_new = np.where((r_new <= -0.99) | ~np.isfinite(r_new), (r - 0.99) / 2, r_new)
        if np.all(np.abs(r_new - r) < 1e-10):
            r = r_new
            break
        r = r_new
    return r


def _irr_fin(f, r, t):
    with np.errstate(all="ignore"):
        v = (f / (1 + r)[:, None] ** t).sum(1)
    escala = np.abs(f).sum(1) + 1
    malos = ~np.isfinite(r) | (np.abs(v) > 1e-6 * escala)
    if malos.any():  # bisección en [-0.99, 10]
        with np.errstate(all="ignore"):
            fb = f[malos]
            lo, hi = np.full(len(fb), -0.99), np.full(len(fb), 10.0)
            flo = (fb / (1 + lo)[:, None] ** t).sum(1)
            fhi = (fb / (1 + hi)[:, None] ** t).sum(1)
            ok = np.sign(flo) != np.sign(fhi)
            for _ in range(200):
                mid = (lo + hi) / 2
                fm = (fb / (1 + mid)[:, None] ** t).sum(1)
                izq = np.sign(fm) == np.sign(flo)
                lo, flo = np.where(izq, mid, lo), np.where(izq, fm, flo)
                hi = np.where(izq, hi, mid)
            r[malos] = np.where(ok, (lo + hi) / 2, np.nan)
    sin_cambio = ~((f > 0).any(1) & (f < 0).any(1))   # Excel devuelve #¡NUM!
    r[sin_cambio] = np.nan
    return r


def mirr_vec(flujos, tasa_fin, tasa_reinv):
    f = np.atleast_2d(flujos)
    T = f.shape[1]
    t = np.arange(T)
    neg = np.where(f < 0, f, 0)
    pos = np.where(f > 0, f, 0)
    pv_neg = (neg / (1 + tasa_fin) ** t).sum(1)
    fv_pos = (pos * (1 + tasa_reinv) ** (T - 1 - t)).sum(1)
    with np.errstate(divide="ignore", invalid="ignore"):
        m = (fv_pos / -pv_neg) ** (1 / (T - 1)) - 1
    return np.where(np.isfinite(m), m, np.nan)


def payback(acumulado):
    """Año (1..20) en que el acumulado pasa a positivo; NaN si nunca."""
    pos = acumulado > 0
    idx = pos.argmax(1).astype(float) + 1
    idx[~pos.any(1)] = np.nan
    return idx


def _pmt(tasa, n, pv):
    with np.errstate(divide="ignore", invalid="ignore"):
        return np.where(tasa == 0, pv / n, pv * tasa / (1 - (1 + tasa) ** -n))


# ----------------------------------------------------------------------------
# Cálculo del modelo
# ----------------------------------------------------------------------------
def _col(x, n):
    """Escalar o vector (N,) -> columna (N,1)."""
    a = np.asarray(x, dtype=float)
    if a.ndim == 0:
        return np.full((n, 1), float(a))
    return a.reshape(n, 1)


def calcular(p: Parametros, n: int = 1, **cambios) -> dict:
    """
    Calcula el modelo. Cualquier atributo de Parametros puede pasarse en `cambios`
    como escalar o como vector de largo n (un valor por escenario).
    Extras admitidos:
      factor_transito    multiplica el tránsito (UTEQUIS) base
      shock_crecimiento  matriz (n, 20) que se suma al crecimiento de cada año
    """
    q = p.copia()
    extra = {k: cambios.pop(k) for k in ["factor_transito", "shock_crecimiento"] if k in cambios}
    vec = {}
    for k, v in cambios.items():
        if not hasattr(q, k):
            raise KeyError(f"Parámetro desconocido: {k}")
        if np.ndim(v) > 0 and np.size(v) == n and not isinstance(getattr(q, k), np.ndarray):
            vec[k] = np.asarray(v, dtype=float)
        else:
            setattr(q, k, v)
    V = lambda k: _col(vec.get(k, getattr(q, k)), n)  # parámetro escalar como (n,1)
    fila = lambda a: np.broadcast_to(np.asarray(a, float), (n, ANIOS))

    T = ANIOS
    k_idx = np.arange(1, T + 1)
    plazo20 = q.escenario_plazo == 2

    # ---------------- Ingresos (FLUJO filas 73-76) ----------------
    g = np.zeros((n, T))
    g[:, 1:] = V("crecimiento")
    if "shock_crecimiento" in extra:
        g[:, 1:] += np.asarray(extra["shock_crecimiento"], float).reshape(n, T)[:, 1:]
    uteq = V("uteq") * _col(extra.get("factor_transito", 1.0), n)
    tarifa = V("tarifa")
    hp, hn, ho = fila(q.h_peajes), fila(q.h_peajes_nuevos), fila(q.h_otros)
    factores_np = [V("np_anio2"), V("np_anio3"), V("np_anio4"), V("np_anio5")]
    peajes = np.zeros((n, T))
    acum = np.ones((n, 1))
    for j in range(1, T):  # j = índice 0-based; año j+1
        acum = acum * (1 + g[:, j:j + 1])
        if j <= 4:
            peajes[:, j:j + 1] = uteq * tarifa * factores_np[j - 1] * acum * hp[:, j:j + 1]
        else:
            peajes[:, j:j + 1] = peajes[:, j - 1:j] * (1 + g[:, j:j + 1]) * hp[:, j:j + 1]
    adic = np.zeros((n, T))
    for j in range(1, T):
        base = V("uteq_adic") * tarifa if j == 1 else adic[:, j - 1:j]
        adic[:, j:j + 1] = base * (1 + g[:, j:j + 1]) * hn[:, j:j + 1]
    otros = (peajes + adic) * 0.01 * ho
    ingresos_op = peajes + adic + otros

    # ---------------- CAPEX ----------------
    s_ob, s_rep = V("sens_obras"), V("sens_repav")
    obras = fila(q.obras) * (1 + s_ob)
    obras_pv = np.zeros((n, T)); obras_pv[:, 0] = obras[:, 0]
    obras_ob = np.zeros((n, T)); obras_ob[:, 1:] = obras[:, 1:]
    obras_pv *= fila(q.h_obras_pv)
    obras_ob *= fila(q.h_obras_ob)
    repav = fila(q.repav) * (1 + s_rep) * fila(q.h_repav)
    capex_bruto = obras_pv + obras_ob + repav            # FLUJO filas 94-96
    corte = np.zeros(T, bool) if plazo20 else (k_idx > 15)  # escenario 15 años
    capex = np.where(corte, 0.0, capex_bruto)             # FLUJO fila 97
    capex_total = capex.sum(1, keepdims=True)  # FLUJO!W97

    # ---------------- OPEX ----------------
    cym = fila(q.cym) * (1 + V("sens_cym")) * fila(q.h_cym)
    aten = fila(q.atencion) * (1 + V("sens_atencion")) * fila(q.h_atencion)
    adm = fila(q.administracion) * (1 + V("sens_admin")) * fila(q.h_admin)
    expl = fila(q.explotacion) * (1 + V("sens_explotacion")) * fila(q.h_explotacion)
    opex = cym + aten + adm + expl

    # ---------------- Garantías (CONTROL F44/F45/F55/F56) ----------------
    g12 = (obras_pv + obras_ob).sum(1, keepdims=True)
    g13 = repav.sum(1, keepdims=True)
    g14 = opex.sum(1, keepdims=True)
    f50 = np.round(((g12 + g13) * 0.03) / 1e8) * 1e8
    f51 = np.round((g14 * 0.015) / 1e8) * 1e8
    f44 = q.gar_f39 * q.gar_g39 + q.gar_f40 * q.gar_g40
    f45 = q.gar_f39 * q.gar_g39 + q.gar_f41 * q.gar_g40
    f55 = f50 * q.cau_g50 + f51 * q.cau_g51
    garantias = np.where(k_idx <= 5, f44 + f55, f45 + f55)

    # ---------------- Préstamo ----------------
    credito = V("pct_deuda") * capex_total           # CONTROL!G24
    tna = V("tna")
    nc = int(q.n_cuotas)
    con_gracia = str(q.gracia).strip().upper() != "NO"
    saldo0 = credito * (1 + tna) if con_gracia else credito
    gastos_adm = credito * q.gastos_admin_prestamo
    cuotas = np.zeros((n, max(nc, 1)))
    intereses = np.zeros((n, max(nc, 1)))
    amort_k = np.zeros((n, max(nc, 1)))
    saldo = saldo0.copy()
    pmt = _pmt(tna, nc, saldo0)
    for j in range(nc):
        inter = tna * saldo
        if q.sistema == 1:
            cuota = pmt
            am = cuota - inter
        else:
            am = saldo0 / nc
            cuota = inter + am
        saldo = saldo - am
        cuotas[:, j:j + 1], intereses[:, j:j + 1], amort_k[:, j:j + 1] = cuota, inter, am

    def cuota_n(m):  # cuota m (1-based), 0 si no existe
        return cuotas[:, m - 1] if 1 <= m <= nc else np.zeros(n)

    deuda = np.zeros((n, T))
    for k in range(1, T + 1):
        if con_gracia:
            val = np.zeros(n) if k == 1 else (cuota_n(1) + gastos_adm[:, 0] if k == 2 else cuota_n(k - 1))
        else:
            val = cuota_n(1) + gastos_adm[:, 0] if k == 1 else cuota_n(k)
        if k >= 16 and not plazo20:
            val = np.zeros(n)
        deuda[:, k - 1] = val
    ingreso_credito = np.zeros((n, T)); ingreso_credito[:, 0:1] = credito
    total_ingresos = np.where(corte, 0.0, ingresos_op + ingreso_credito)   # FLUJO fila 77

    # ---------------- Impuestos ----------------
    iva = V("iva")
    iibb = ingresos_op / 1.21 * V("iibb")
    sellos = np.zeros((n, T)); sellos[:, :5] = capex_total / (1 + iva) * V("sellos") / 5
    municipales = np.where(k_idx == 1, ingresos_op, total_ingresos) / (1 + iva) * V("municipales")
    debcred = total_ingresos * V("deb_cred")

    def neto_iva(x, t):
        return x * t / (1 + t)
    t_cym, t_at, t_ad, t_ex = V("iva_cym"), V("iva_atencion"), V("iva_admin"), V("iva_explotacion")
    t_cap = V("iva_capex")
    iva_opex = neto_iva(cym, t_cym) + neto_iva(aten, t_at) + neto_iva(adm, t_ad) + neto_iva(expl, t_ex)
    iva_credito = iva_opex + neto_iva(capex, t_cap) + neto_iva(garantias, iva)
    iva_debito = neto_iva(ingresos_op, iva)
    posicion = iva_debito - iva_credito
    iva_pago = np.zeros((n, T))
    acc_prev = np.zeros(n)
    for j in range(T):
        s = posicion[:, j] + acc_prev
        acc = np.where(s < 0, s, posicion[:, j])
        pago = np.where(acc < 0, 0, np.where(acc_prev < 0, acc + acc_prev, acc))
        iva_pago[:, j] = pago
        acc_prev = acc

    # Amortizaciones impositivas
    pct = V("pct_inv_gasto")
    inv_obras = (obras_pv + obras_ob) * pct / (1 + t_cap)
    inv_obras[:, 7:] = 0                     # solo años 1..7 en la hoja AMORTIZACIONES
    inv_rep = repav * pct / (1 + t_cap)
    amort = np.zeros((n, T))
    for j in range(T):  # inversión del año j+1
        if q.variante_amort == 1:
            per_ob = T - j
        elif q.variante_amort == 2:
            per_ob = 5
        else:
            per_ob = 1
        per_rep = min(5, T - j) if q.variante_amort in (1, 2) else 1
        if j < 7:
            amort[:, j:j + per_ob] += inv_obras[:, j:j + 1] / per_ob
        amort[:, j:j + per_rep] += inv_rep[:, j:j + 1] / per_rep

    ingresos_gan = np.where(k_idx == 1, 0.0, total_ingresos) / (1 + iva)
    gastos_gan = opex - iva_opex + garantias / (1 + iva)
    imp_deducibles = iibb + sellos + municipales + debcred
    base_pre = ingresos_gan - gastos_gan - imp_deducibles
    tope_int = np.where(base_pre > 0, base_pre * V("pct_ded_intereses"), 0)
    int_ded = np.zeros((n, T))
    for k in range(2, T + 1):
        if k - 1 <= nc:
            int_ded[:, k - 1] = np.minimum(tope_int[:, k - 1], intereses[:, k - 2])
    base_imp = base_pre - int_ded - amort
    ganancias = np.zeros((n, T))
    cum_prev = np.zeros(n)
    tg = V("ganancias")[:, 0]
    for j in range(T):
        s = base_imp[:, j] + cum_prev
        ganancias[:, j] = np.where(base_imp[:, j] < 0, 0, np.where(s < 0, 0, s * tg))
        cum_prev = np.where(s > 0, 0, s)

    impuestos = iva_pago + ganancias + iibb + municipales + sellos + debcred

    # ---------------- Flujo ----------------
    subtotal = np.where(corte, 0.0, opex + deuda + impuestos)   # FLUJO fila 91
    resultado = total_ingresos - subtotal - garantias
    flujo = resultado - capex                       # FLUJO fila 45
    acumulado = np.where(corte, 0.0, np.cumsum(flujo, axis=1))  # FLUJO fila 46
    egresos = subtotal + capex + garantias          # FLUJO fila 43
    T_eval = 20 if plazo20 else 15

    tasa = V("tasa_descuento")[:, 0]
    van = npv_excel(tasa, flujo)
    van_egresos = npv_excel(tasa, egresos)
    tir = irr_vec(flujo[:, :T_eval])
    tirm = mirr_vec(flujo[:, :T_eval], tna[:, 0:1], V("tasa_descuento"))
    vai = npv_excel(tasa, total_ingresos)

    return dict(
        anios=np.arange(q.anio_inicio, q.anio_inicio + T),
        peajes=peajes, peajes_adic=adic, otros=otros, ingreso_credito=ingreso_credito,
        total_ingresos=total_ingresos,
        cym=cym, atencion=aten, administracion=adm, explotacion=expl, opex=opex,
        deuda=deuda, iva_pago=iva_pago, ganancias=ganancias, iibb=iibb, municipales=municipales,
        sellos=sellos, debcred=debcred, impuestos=impuestos,
        obras_pv=obras_pv, obras_ob=obras_ob, repav=repav, capex=capex, garantias=garantias,
        resultado=resultado, flujo=flujo, acumulado=acumulado, egresos=egresos,
        amort_impositiva=amort, base_imponible=base_imp,
        tir=tir, tirm=tirm, van=van, van_vae=van / van_egresos, vai_vae=vai / van_egresos,
        payback=payback(acumulado),
        prestamo=dict(monto=credito[:, 0], saldo_inicial=saldo0[:, 0], gastos_adm=gastos_adm[:, 0],
                      cuotas=cuotas, intereses=intereses, amortizacion=amort_k),
    )


def buscar_tarifa(p: Parametros, metrica: str, objetivo: float, lo=100.0, hi=100_000.0, **cambios):
    """Tarifa que lleva la métrica ('tir', 'van' o 'van_vae') al objetivo (bisección)."""
    def f(t):
        r = calcular(p, tarifa=t, **cambios)
        v = float(r[metrica][0])
        if not np.isfinite(v):  # TIR indefinida: flujo todo negativo (-1) o todo positivo (+10)
            v = -1.0 if r["flujo"][0].sum() < 0 else 10.0
        return v - objetivo
    flo, fhi = f(lo), f(hi)
    if np.sign(flo) == np.sign(fhi):
        return None
    for _ in range(100):
        mid = (lo + hi) / 2
        fm = f(mid)
        if abs(fm) < 1e-9 or hi - lo < 1e-6:
            return mid
        if np.sign(fm) == np.sign(flo):
            lo, flo = mid, fm
        else:
            hi = mid
    return (lo + hi) / 2
