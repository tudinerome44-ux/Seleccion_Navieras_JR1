#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
cubo_navieras.py  -  Demo del modelo MILP de seleccion de naviera (J&R Global Logistic)

Dos cubos de costos logisticos en destino (Callao), ambos con ejes:
    i = naviera (13)   |   v = volumen   |   k = peligrosidad
    FCL: v = 20', 40', 40'HC (tarifa por contenedor)
    LCL: v = rangos de m3 (1-3, 3-6, 6-10, 10-15) (tarifa por m3)
    k  : General, IMO 3, IMO 4.1, IMO 8, IMO 9

Flujo:  1) el operador indica FCL o LCL  ->  el script elige el cubo
        2) ingresa carga + cotizaciones del agente (flete y transito)
        3) C_log se lee del cubo, se suma al flete y se resuelve el MILP
           (PuLP si esta instalado; si no, equivalente por enumeracion)

Uso:
    python cubo_navieras.py                 # modo interactivo
    python cubo_navieras.py --demo          # 3 escenarios de ejemplo
    python cubo_navieras.py --exportar      # escribe datos_cubos.xlsx
    python cubo_navieras.py --datos datos_cubos.xlsx   # usar datos reales
    python cubo_navieras.py --json solicitud.json      # solicitud desde archivo

TODOS LOS DATOS SON ILUSTRATIVOS (ancla: tabla de tarifas 40' general del equipo,
resto derivado con multiplicadores y semilla fija). Reemplazar por datos reales
editando el Excel exportado y cargandolo con --datos.
"""
import argparse
import json
import sys

import numpy as np
import pandas as pd

try:
    import pulp
    HAY_PULP = True
except ImportError:
    HAY_PULP = False

# --------------------------------------------------------------------------
# 1. DATOS BASE (ancla: tabla "Registro de tarifas", 11/06/2026, USD)
# --------------------------------------------------------------------------
TC = 3.402  # S/ por USD (implicito en los totales de la tabla; PIL y HMM venian en S/)

# THC, DOC = emision + gastos admin + VB (por BL, carga general, 40')
ANCLA = {
    "COSCO":       dict(THC=86.0,  DOC=236.00),
    "OOCL":        dict(THC=86.0,  DOC=236.00),
    "ONE":         dict(THC=185.0, DOC=330.40),
    "MAERSK":      dict(THC=165.0, DOC=35.00 + 150.50),
    "EVERGREEN":   dict(THC=85.0,  DOC=336.30),
    "CMA CGM":     dict(THC=119.0, DOC=307.54),
    "HAPAG LLOYD": dict(THC=95.0,  DOC=77.88 + 342.20),
    "YANG MING":   dict(THC=89.0,  DOC=420.08),
    "WAN HAI":     dict(THC=100.0, DOC=418.90),
    "MSC":         dict(THC=65.0,  DOC=67.26 + 462.56),
    "PIL":         dict(THC=110.0, DOC=153.40 / TC + 378.78),
    "ZIM":         dict(THC=108.0, DOC=448.40),
    "HMM":         dict(THC=95.0,  DOC=1293.28 / TC),
}
TOTALES_TABLA = {  # columna TOTALES de la imagen, para verificar el ancla
    "COSCO": 322.00, "OOCL": 322.00, "ONE": 515.40, "MAERSK": 350.50,
    "EVERGREEN": 421.30, "CMA CGM": 426.54, "HAPAG LLOYD": 515.08,
    "YANG MING": 509.08, "WAN HAI": 518.90, "MSC": 594.82, "PIL": 533.87,
    "ZIM": 556.40, "HMM": 475.15,
}

NAVIERAS = list(ANCLA)
CLASES = ["General", "3", "4.1", "8", "9"]
FCL_V = ["20'", "40'", "40'HC"]
LCL_V = ["1-3 m3", "3-6 m3", "6-10 m3", "10-15 m3"]
LCL_RANGOS = [(0, 3), (3, 6), (6, 10), (10, 15)]

# multiplicadores por peligrosidad (orden = CLASES)
M_THC_FCL = dict(zip(CLASES, [1.00, 1.35, 1.30, 1.45, 1.25]))
M_THC_LCL = dict(zip(CLASES, [1.00, 1.60, 1.50, 1.80, 1.40]))
M_VB      = dict(zip(CLASES, [1.00, 1.20, 1.20, 1.25, 1.15]))
M_TRAS    = dict(zip(CLASES, [1.00, 1.40, 1.40, 1.50, 1.30]))
M_DEMUR   = dict(zip(CLASES, [1.00, 1.30, 1.30, 1.35, 1.25]))
M_TRANS   = dict(zip(CLASES, [1.00, 1.15, 1.15, 1.15, 1.15]))
M_VOL_FCL = {"20'": 0.78, "40'": 1.00, "40'HC": 1.03}
M_VOL_LCL = dict(zip(LCL_V, [1.00, 0.95, 0.90, 0.86]))

# clases que ciertas navieras NO aceptan (celda no elegible = infinito)
RECHAZA_FCL = {"ZIM": {"4.1"}, "HMM": {"3"}, "WAN HAI": {"4.1", "8"}, "PIL": {"4.1"}}
RECHAZA_LCL = {  # carga peligrosa en consolidado: aun mas restringida
    "COSCO": {"3", "4.1", "8"}, "OOCL": {"3", "4.1", "8"}, "ONE": {"4.1"},
    "EVERGREEN": {"3", "4.1", "8"}, "YANG MING": {"3", "4.1", "8"},
    "WAN HAI": {"3", "4.1", "8"}, "PIL": {"3", "4.1"}, "ZIM": {"4.1", "8"},
    "HMM": {"3", "4.1", "8"}, "CMA CGM": {"4.1"},
}

COLS = ["THC", "DESC", "VB", "TRANS", "TRASLADO", "DEMUR_DIA",
        "ALM_DIA", "ALM_LIBRES", "CAP", "ELEGIBLE"]


# --------------------------------------------------------------------------
# 2. GENERACION DE LOS CUBOS
# --------------------------------------------------------------------------
def _ruido(rng, pct):
    return 1 + rng.uniform(-pct, pct)


def generar_cubos(semilla=2026):
    """Devuelve (cubo_fcl, cubo_lcl): DataFrames indexados por (naviera, v, k)."""
    rng = np.random.default_rng(semilla)
    # parametros propios de cada naviera (no dependen de v ni k)
    p = {}
    for n in NAVIERAS:
        p[n] = dict(
            trans=rng.uniform(25, 40),       # transmision por BL
            tras=rng.uniform(60, 110),       # traccion por contenedor 40'
            demur=rng.uniform(85, 115),      # demurrage USD/dia 40'
            desc=rng.uniform(12, 20),        # desconsolidacion USD/m3
            tras_m3=rng.uniform(5, 9),       # traccion LCL USD/m3
            cap_fcl=int(rng.integers(10, 50)),
            cap_lcl=float(rng.integers(40, 150)),
        )

    filas_fcl, filas_lcl = [], []
    for n in NAVIERAS:
        a, q = ANCLA[n], p[n]
        for k in CLASES:
            vb = a["DOC"] * M_VB[k]                       # depende de (i, k)
            # ---------------- FCL ----------------
            for v in FCL_V:
                f = M_VOL_FCL[v]
                filas_fcl.append(dict(
                    naviera=n, v=v, k=k,
                    THC=a["THC"] * f * M_THC_FCL[k] * _ruido(rng, 0.02),
                    DESC=0.0,                              # FCL no se desconsolida
                    VB=vb,
                    TRANS=q["trans"] * M_TRANS[k],
                    TRASLADO=q["tras"] * (0.8 if v == "20'" else 1.0) * M_TRAS[k],
                    DEMUR_DIA=q["demur"] * (0.6 if v == "20'" else 1.0) * M_DEMUR[k],
                    ALM_DIA=(20 if v == "20'" else 30) * (1.5 if k != "General" else 1.0),
                    ALM_LIBRES=3 if k == "General" else 0,
                    CAP=q["cap_fcl"] if k == "General" else max(2, q["cap_fcl"] // 4),
                    ELEGIBLE=k not in RECHAZA_FCL.get(n, set()),
                ))
            # ---------------- LCL ----------------
            for v in LCL_V:
                f = M_VOL_LCL[v]
                filas_lcl.append(dict(
                    naviera=n, v=v, k=k,
                    THC=(6 + 0.10 * a["THC"]) * f * M_THC_LCL[k] * _ruido(rng, 0.02),
                    DESC=q["desc"] * f * (1.5 if k != "General" else 1.0),
                    VB=vb * 0.4,                           # BL de consolidado
                    TRANS=q["trans"] * 1.1 * M_TRANS[k],
                    TRASLADO=q["tras_m3"] * f * M_TRAS[k],
                    DEMUR_DIA=0.0,                         # LCL no tiene demurrage
                    ALM_DIA=3.5 * (1.6 if k != "General" else 1.0),
                    ALM_LIBRES=1 if k == "General" else 0,
                    CAP=q["cap_lcl"] if k == "General" else q["cap_lcl"] / 4,
                    ELEGIBLE=k not in RECHAZA_LCL.get(n, set()),
                ))
    idx = ["naviera", "v", "k"]
    fcl = pd.DataFrame(filas_fcl).set_index(idx)[COLS]
    lcl = pd.DataFrame(filas_lcl).set_index(idx)[COLS]
    return fcl, lcl


def exportar_excel(fcl, lcl, ruta="datos_cubos.xlsx"):
    leyenda = pd.DataFrame({"Campo": [
        "Moneda", "Tipo de cambio", "Indices", "FCL", "LCL", "VB",
        "ELEGIBLE", "CAP", "Origen de los datos"], "Detalle": [
        "USD", f"S/ {TC} por USD", "naviera (i), v (volumen), k (peligrosidad)",
        "Tarifas por contenedor (excepto VB y TRANS, que son por BL)",
        "Tarifas por m3 (excepto VB y TRANS, que son por BL)",
        "VB incluye emision y gastos admin. (por BL). Repetido por v: depende solo de (i,k)",
        "FALSE = la naviera no acepta esa clase (celda no elegible)",
        "FCL: contenedores | LCL: m3",
        "ILUSTRATIVOS: ancla = tabla del equipo (40' general); resto derivado. "
        "Reemplazar por datos reales y cargar con --datos"]})
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        leyenda.to_excel(w, sheet_name="Leyenda", index=False)
        fcl.round(2).reset_index().to_excel(w, sheet_name="FCL", index=False)
        lcl.round(2).reset_index().to_excel(w, sheet_name="LCL", index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 16
    return ruta


def cargar_excel(ruta):
    idx = ["naviera", "v", "k"]
    out = []
    for hoja in ("FCL", "LCL"):
        df = pd.read_excel(ruta, sheet_name=hoja, dtype={"k": str})
        out.append(df.set_index(idx)[COLS])
    return out[0], out[1]


# --------------------------------------------------------------------------
# 3. C_LOG DESDE EL CUBO
# --------------------------------------------------------------------------
def volumen_lcl(cbm):
    for etiqueta, (lo, hi) in zip(LCL_V, LCL_RANGOS):
        if lo < cbm <= hi:
            return etiqueta
    raise ValueError("LCL soportado entre 0 y 15 m3; para mas, usar FCL")


def costo_logistico(cubos, s, naviera):
    """C_log de una naviera para la solicitud s. None si no es elegible o no hay capacidad.

    FCL (q = n contenedores):  q*(THC+DESC+TRASLADO+DEMUR_DIA*D+ALM) + VB + TRANS
    LCL (q = m3, minimo 1):    q*(THC+DESC+TRASLADO+ALM)             + VB + TRANS
    VB y TRANS son por BL (una vez por embarque).
    """
    mod, k = s["modalidad"], s["clase"]
    cubo = cubos[mod]
    if mod == "FCL":
        q, v = s["contenedores"], s["contenedor"]
    else:
        q = max(s["cbm"], 1.0)
        v = volumen_lcl(s["cbm"])
    fila = cubo.loc[(naviera, v, k)]
    if not fila["ELEGIBLE"]:
        return None, "no acepta esta clase"
    if q > fila["CAP"]:
        return None, "sin capacidad"
    d = s.get("dias_demora", 0) if mod == "FCL" else 0
    alm = max(0, s.get("dias_alm", 0) - fila["ALM_LIBRES"]) * fila["ALM_DIA"]
    comp = dict(
        THC=fila["THC"] * q, DESC=fila["DESC"] * q, VB=fila["VB"], TRANS=fila["TRANS"],
        DEMUR=fila["DEMUR_DIA"] * d * (q if mod == "FCL" else 1),
        TRASLADO=fila["TRASLADO"] * q,
        TIEMPOALM=alm * q,
    )
    comp["C_LOG"] = sum(comp.values())
    return comp, None


# --------------------------------------------------------------------------
# 4. OPTIMIZACION (MILP)
# --------------------------------------------------------------------------
def _resolver_pulp(candidatos, pmax, tmax):
    m = pulp.LpProblem("seleccion_naviera", pulp.LpMinimize)
    # PuLP 4 crea las variables desde el problema; PuLP 3 y anteriores
    # todavía usan el constructor LpVariable.
    if hasattr(m, "add_variable"):
        x = {c["naviera"]: m.add_variable(f"x_{j}", cat="Binary")
             for j, c in enumerate(candidatos)}
    else:
        x = {c["naviera"]: pulp.LpVariable(f"x_{j}", cat="Binary")
             for j, c in enumerate(candidatos)}
    m += pulp.lpSum(c["total"] * x[c["naviera"]] for c in candidatos)
    m += pulp.lpSum(x.values()) == 1
    m += pulp.lpSum(c["total"] * x[c["naviera"]] for c in candidatos) <= pmax
    m += pulp.lpSum(c["transito"] * x[c["naviera"]] for c in candidatos) <= tmax

    # CBC ya no viene incluido con PuLP 4. Detectamos el solver antes de
    # llamar a solve(), y conservamos soporte para el nombre antiguo en PuLP 3.
    if hasattr(pulp, "COIN_CMD"):
        solver = pulp.COIN_CMD(msg=False)
        if not solver.available() and hasattr(pulp, "PULP_CBC_CMD"):
            solver = pulp.PULP_CBC_CMD(msg=False)
    elif hasattr(pulp, "PULP_CBC_CMD"):
        solver = pulp.PULP_CBC_CMD(msg=False)
    else:
        raise RuntimeError("No hay un solver CBC disponible")
    if not solver.available():
        raise RuntimeError("CBC no está instalado; instala PuLP con el extra [cbc]")

    resultado = m.solve(solver)
    if hasattr(resultado, "status"):
        optimo = resultado.status == pulp.LpSolveStatus.Optimal
    else:
        optimo = pulp.LpStatus[m.status] == "Optimal"
    if not optimo:
        return None, "infactible (presupuesto/plazo)"
    for nav, var in x.items():
        if var.value() is not None and var.value() > 0.5:
            return nav, f"PuLP/CBC {getattr(pulp, '__version__', '')}"
    return None, "infactible (presupuesto/plazo)"


def resolver(candidatos, pmax, tmax):
    """candidatos: lista de dicts con 'naviera','total','transito'. Devuelve nombre optimo o None.

        min  sum total_c * x_c
        s.a. sum x_c = 1 ; sum total_c x_c <= Pmax ; sum T_c x_c <= Tmax ; x_c binaria
    """
    if not candidatos:
        return None, "sin candidatos"
    if HAY_PULP:
        try:
            return _resolver_pulp(candidatos, pmax, tmax)
        except Exception:  # version de PuLP incompatible u otro fallo del solver
            pass
    # respaldo equivalente (mismo resultado que el MILP con un solo X=1)
    ok = [c for c in candidatos if c["total"] <= pmax and c["transito"] <= tmax]
    if not ok:
        return None, "infactible (presupuesto/plazo)"
    motivo = "PuLP no instalado" if not HAY_PULP else "PuLP incompatible"
    return min(ok, key=lambda c: c["total"])["naviera"], f"enumeracion ({motivo})"


def evaluar(cubos, s):
    """s: dict con modalidad, clase, carga, cotizaciones, pmax, tmax. Devuelve (tabla, optima, metodo)."""
    filas, candidatos = [], []
    for c in s["cotizaciones"]:
        nav = c["naviera"].upper()
        comp, motivo = costo_logistico(cubos, s, nav)
        fila = dict(NAVIERA=nav, FLETE=c["flete"], TRANSITO=c["transito"])
        if comp is None:
            fila.update(C_LOG=np.nan, TOTAL=np.nan, ESTADO=f"descartada: {motivo}")
        else:
            total = c["flete"] + comp["C_LOG"]
            fila.update({k: v for k, v in comp.items()}, TOTAL=total)
            motivos = []
            if total > s["pmax"]:
                motivos.append("excede presupuesto")
            if c["transito"] > s["tmax"]:
                motivos.append("excede plazo")
            fila["ESTADO"] = "ok" if not motivos else "descartada: " + " y ".join(motivos)
            candidatos.append(dict(naviera=nav, total=total, transito=c["transito"]))
        filas.append(fila)
    opt, metodo = resolver(
        [c for c in candidatos], s["pmax"], s["tmax"])
    tabla = pd.DataFrame(filas)
    tabla["OPTIMA"] = np.where(tabla["NAVIERA"] == opt, "<<< ELEGIDA", "")
    return tabla, opt, metodo


def mostrar(s, tabla, opt, metodo):
    mod = s["modalidad"]
    carga = (f"{s['contenedores']} x {s['contenedor']}" if mod == "FCL"
             else f"{s['cbm']} m3 ({volumen_lcl(s['cbm'])})")
    print("=" * 100)
    print(f"{mod} | carga: {carga} | clase: {s['clase']} | Pmax: ${s['pmax']:,.0f} | "
          f"Tmax: {s['tmax']} dias")
    print("=" * 100)
    cols = ["NAVIERA", "FLETE", "THC", "DESC", "VB", "TRANS", "DEMUR", "TRASLADO",
            "TIEMPOALM", "C_LOG", "TOTAL", "TRANSITO", "ESTADO", "OPTIMA"]
    cols = [c for c in cols if c in tabla.columns]
    t = tabla[cols].sort_values("TOTAL", na_position="last")
    print(t.to_string(index=False, float_format=lambda x: f"{x:,.2f}"))
    print("-" * 100)
    if opt:
        r = tabla[tabla["NAVIERA"] == opt].iloc[0]
        mas_barata = tabla.loc[tabla["FLETE"].idxmin(), "NAVIERA"]
        print(f"Naviera optima: {opt}  (total ${r['TOTAL']:,.2f}, {r['TRANSITO']} dias)")
        if mas_barata != opt:
            f = tabla[tabla["NAVIERA"] == mas_barata].iloc[0]
            print(f"Ojo: el menor FLETE era {mas_barata} (${f['FLETE']:,.2f}) pero su total es "
                  f"{'$%s' % format(f['TOTAL'], ',.2f') if pd.notna(f['TOTAL']) else 'no viable'}.")
    else:
        print("Sin solucion: ninguna cotizacion cumple el presupuesto y el plazo.")
    print()


# --------------------------------------------------------------------------
# 5. ENTRADA (interactiva / demo / json)
# --------------------------------------------------------------------------
def pedir(texto, opciones=None, tipo=str, defecto=None):
    while True:
        extra = f" [{'/'.join(map(str, opciones))}]" if opciones else ""
        d = f" (Enter = {defecto})" if defecto is not None else ""
        r = input(f"{texto}{extra}{d}: ").strip()
        if not r and defecto is not None:
            return defecto
        try:
            val = tipo(r)
        except ValueError:
            print("  valor invalido"); continue
        if opciones:
            m = [o for o in opciones if str(o).upper() == str(val).upper()]
            if not m:
                print("  opcion no valida"); continue
            val = m[0]
        return val


def solicitud_interactiva():
    s = {}
    s["modalidad"] = pedir("Modalidad", ["FCL", "LCL"])
    if s["modalidad"] == "FCL":
        s["contenedor"] = pedir("Tipo de contenedor", FCL_V)
        s["contenedores"] = pedir("Cantidad de contenedores", tipo=int, defecto=1)
        s["dias_demora"] = pedir("Dias de demora en devolver el vacio (D)", tipo=int, defecto=0)
    else:
        s["cbm"] = pedir("Volumen en m3 (0-15)", tipo=float)
    s["clase"] = pedir("Peligrosidad (General o clase IMO)", CLASES, defecto="General")
    s["dias_alm"] = pedir("Dias de almacenaje en deposito temporal", tipo=int, defecto=0)
    s["pmax"] = pedir("Presupuesto maximo del cliente (USD)", tipo=float)
    s["tmax"] = pedir("Plazo maximo (dias)", tipo=int)
    n = pedir("Numero de cotizaciones del agente", tipo=int, defecto=5)
    s["cotizaciones"] = []
    for j in range(n):
        print(f"-- Cotizacion {j + 1}")
        nav = pedir("   Naviera", NAVIERAS)
        s["cotizaciones"].append(dict(
            naviera=nav,
            flete=pedir("   Flete total cotizado en origen (USD)", tipo=float),
            transito=pedir("   Dias de transito", tipo=int)))
    return s


DEMOS = [
    dict(modalidad="FCL", contenedor="40'", contenedores=2, clase="General",
         dias_demora=4, dias_alm=5, pmax=6400, tmax=36,
         cotizaciones=[dict(naviera="MSC", flete=4500, transito=34),
                       dict(naviera="HMM", flete=4350, transito=33),
                       dict(naviera="COSCO", flete=4600, transito=35),
                       dict(naviera="ONE", flete=4400, transito=30),
                       dict(naviera="MAERSK", flete=4700, transito=29)]),
    dict(modalidad="LCL", cbm=4.5, clase="General", dias_alm=3, pmax=900, tmax=42,
         cotizaciones=[dict(naviera="MSC", flete=330, transito=40),
                       dict(naviera="HMM", flete=320, transito=41),
                       dict(naviera="COSCO", flete=360, transito=38),
                       dict(naviera="ONE", flete=375, transito=36),
                       dict(naviera="EVERGREEN", flete=350, transito=44)]),
    dict(modalidad="FCL", contenedor="20'", contenedores=1, clase="8",
         dias_demora=2, dias_alm=3, pmax=4200, tmax=40,
         cotizaciones=[dict(naviera="WAN HAI", flete=2400, transito=35),
                       dict(naviera="MSC", flete=2500, transito=36),
                       dict(naviera="ZIM", flete=2450, transito=33),
                       dict(naviera="HMM", flete=2350, transito=38),
                       dict(naviera="CMA CGM", flete=2600, transito=32)]),
]


def verificar_ancla(fcl):
    """El cubo FCL 40' general debe reproducir la columna TOTALES de la tabla."""
    ok = True
    for n, tot in TOTALES_TABLA.items():
        f = fcl.loc[(n, "40'", "General")]
        calc = ANCLA[n]["THC"] + f["VB"]
        if abs(calc - tot) > 0.05:
            ok = False
            print(f"  desvio en {n}: tabla {tot:.2f} vs cubo {calc:.2f}")
    print("Ancla vs tabla del equipo:", "OK (13/13 navieras coinciden)" if ok else "CON DESVIOS")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument("--demo", action="store_true")
    ap.add_argument("--exportar", action="store_true")
    ap.add_argument("--datos", help="Excel con hojas FCL y LCL (datos reales)")
    ap.add_argument("--json", help="solicitud en JSON")
    ap.add_argument("--verificar", action="store_true")
    a = ap.parse_args()

    fcl, lcl = cargar_excel(a.datos) if a.datos else generar_cubos()
    cubos = {"FCL": fcl, "LCL": lcl}
    print(f"Cubos listos: FCL {fcl.shape[0]} celdas | LCL {lcl.shape[0]} celdas\n")

    if a.verificar:
        verificar_ancla(fcl)
    if a.exportar:
        print("Excel escrito en:", exportar_excel(fcl, lcl))
    if a.demo:
        for s in DEMOS:
            mostrar(s, *evaluar(cubos, s))
    elif a.json:
        with open(a.json, encoding="utf-8") as fh:
            s = json.load(fh)
        mostrar(s, *evaluar(cubos, s))
    elif not (a.exportar or a.verificar):
        s = solicitud_interactiva()
        mostrar(s, *evaluar(cubos, s))


if __name__ == "__main__":
    main()
