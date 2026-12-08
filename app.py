"""Aplicación Streamlit para el modelo original de selección de naviera."""
from collections import Counter
from hashlib import sha256
from html import escape
from io import BytesIO
import json
import logging
from math import isfinite
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen import canvas

from cubo_navieras import (
    CLASES,
    FCL_V,
    LCL_V,
    NAVIERAS,
    cargar_excel,
    evaluar,
    generar_cubos,
    volumen_lcl,
)


BASE = Path(__file__).resolve().parent
LOG = logging.getLogger(__name__)
NAVY = "#1F3A5F"
GREEN = "#157252"
MUTED = "#52657B"
INK = "#142944"
COMPONENTES = ["FLETE", "THC", "DESC", "VB", "TRANS", "DEMUR", "TRASLADO", "TIEMPOALM"]
COLORES = ["#294A73", "#4F76A7", "#9DB8D5", "#4B8D89", "#9DC8BE", "#A98960", "#7986A9", "#CBD7E7"]
COMPARATIVA = {
    "NAVIERA": "Naviera",
    "FLETE": "Flete",
    "C_LOG": "Costo logístico",
    "TOTAL": "Total",
    "TRANSITO": "Tránsito",
    "ESTADO": "Estado",
}
DESGLOSE = {
    "NAVIERA": "Naviera",
    **{columna: columna for columna in COMPONENTES[1:]},
    "C_LOG": "Costo logístico",
    "ESTADO": "Estado",
}
MONEDA = set(COMPONENTES) | {"C_LOG", "TOTAL"}
RESTRICCIONES = "La opción de menor flete no cumple las restricciones del cliente."
CSS = """
<style>
.stApp { background: #f5f7fb; color: #142944; }
[data-testid="stHeader"] { background: #f5f7fb; }
[data-testid="stMainBlockContainer"] { max-width: 1370px; padding-top: 2.7rem; padding-bottom: 4rem; }
[data-testid="stSidebar"] { background: #edf2f8; border-right: 1px solid #dce5ef; }
[data-testid="stFileUploaderDropzoneInstructions"] span,
[data-testid="stFileUploaderDropzoneInstructions"] small,
[data-testid="stFileUploaderDropzone"] > button { font-size: 0; }
[data-testid="stFileUploaderDropzoneInstructions"] span::after {
    content: "Arrastra tu archivo aquí"; font-size: .875rem;
}
[data-testid="stFileUploaderDropzoneInstructions"] small::after {
    content: "Formato .xlsx"; font-size: .75rem;
}
[data-testid="stFileUploaderDropzone"] > button::after { content: "Examinar"; font-size: .875rem; }
.hero, .outcome, .metrics { font-family: "Aptos", "Segoe UI", sans-serif; }
.hero {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
    gap: 1.35rem; padding: 1.85rem 2rem; border-radius: 20px;
    background: linear-gradient(112deg, #162e50 10%, #1f3a5f 59%, #284c73 100%);
    color: #fff; box-shadow: 0 9px 23px #1533541b;
}
.hero h1 { padding: 0; margin: 0; font-size: clamp(1.75rem, 3.1vw, 2.75rem);
    color: #fff; line-height: 1.1; letter-spacing: -.045em; }
.hero .company { margin: .55rem 0 0; color: #deecf9; font-size: 1rem; }
.hero-meta { display: flex; gap: 1.25rem; align-items: flex-start; flex-wrap: wrap; }
.hero-meta div { min-width: 4.2rem; border-left: 1px solid #ffffff42; padding-left: .85rem; }
.hero-meta span, .hero-meta small { display: block; color: #deecf9; font-size: .77rem; }
.hero-meta strong { display: block; font-size: 1.15rem; line-height: 1.35; margin-top: .15rem; }
.hero-meta .method strong { font-size: .92rem; }
.hero-meta .method small { margin-top: .18rem; }
[data-testid="stTabs"] [role="tablist"] { gap: .8rem; margin-top: .35rem; }
[data-testid="stTabs"] [role="tab"] { padding-inline: 1.45rem; min-height: 2.65rem; }
[data-testid="stTabs"] [role="tab"] p { font-weight: 670; }
[data-testid="stForm"], .st-key-solicitud_FCL, .st-key-solicitud_LCL {
    border-radius: 16px; background: #fff; border-color: #dce5ef;
}
.st-key-solicitud_FCL, .st-key-solicitud_LCL { box-shadow: 0 4px 16px #1c3a5d09; }
.stButton button[kind="primary"] { min-height: 2.75rem; font-weight: 690; }
.outcome {
    display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
    gap: .85rem 1.5rem; padding: 1.25rem 1.45rem; border: 1px solid #c6e6d6;
    border-radius: 16px; background: #eef8f2; box-shadow: 0 3px 12px #1533540a;
}
.outcome.unavailable { border-color: #edd9b9; background: #fff8ec; }
.outcome .label { display: block; font-size: .82rem; color: #345e51; font-weight: 650; }
.outcome.unavailable .label { color: #825419; }
.outcome .nav { margin: .15rem 0 .15rem; font-size: 1.9rem; font-weight: 760; line-height: 1.1; }
.outcome .detail { color: #39566b; margin: 0; font-size: .92rem; }
.pill { display: inline-block; border-radius: 100px; padding: .24rem .62rem;
    font-size: .77rem; line-height: 1.35; font-weight: 670; }
.pill.winner { color: #0a5e3e; background: #d7f0e1; }
.pill.viable { color: #345473; background: #edf3fa; }
.pill.rejected { color: #784b13; background: #f7ead8; }
.pill.ineligible { color: #80423f; background: #f7e7e5; }
.metrics { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: .75rem; }
.metric { min-height: 115px; padding: .88rem 1rem; border-radius: 14px;
    background: #fff; border: 1px solid #dce5ef; box-shadow: 0 4px 16px #1c3a5d09; }
.metric .title { color: #52657b; display: block; font-size: .79rem; font-weight: 670; }
.metric strong { display: block; margin: .3rem 0 .13rem; color: #1f3a5f;
    font-size: clamp(1.02rem, 1.55vw, 1.48rem); line-height: 1.15; letter-spacing: -.015em; }
.metric small { display: block; color: #52657b; font-size: .75rem; line-height: 1.32; }
.compare-wrap { overflow-x: auto; background: #fff; border: 1px solid #dce5ef; border-radius: 14px; }
.compare { width: 100%; border-collapse: collapse; font-size: .85rem; }
.compare th, .compare td { text-align: left; padding: .71rem .78rem; border-bottom: 1px solid #e7edf4; }
.compare thead th { color: #274563; background: #edf2f8; white-space: nowrap; }
.compare td.num, .compare th.num { text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }
.compare tbody tr:last-child > * { border-bottom: 0; }
.compare tbody tr.winner { color: #125d43; background: #eef8f2; }
.compare tbody tr.winner th { box-shadow: inset 3px 0 #27835e; }
.compare tbody tr.rejected, .compare tbody tr.ineligible { color: #536376; background: #f3f5f7; }
.compare tbody th { white-space: nowrap; font-weight: 670; }
@media (max-width: 850px) { .metrics { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
@media (max-width: 475px) { .hero { padding: 1.35rem; } .metrics { grid-template-columns: 1fr; } }
</style>
"""


class DatosInvalidos(ValueError):
    """Datos que el usuario puede corregir en la interfaz."""


@st.cache_data(show_spinner=False)
def leer_ejemplo(modalidad):
    with (BASE / f"ejemplo_{modalidad.lower()}.json").open(encoding="utf-8-sig") as archivo:
        ejemplo = json.load(archivo)
    ayuda = ejemplo.pop("_ayuda", {})
    return ejemplo, ayuda


@st.cache_data(show_spinner=False)
def cubos_ilustrativos():
    fcl, lcl = generar_cubos()
    return {"FCL": fcl, "LCL": lcl}


@st.cache_data(show_spinner=False)
def cubos_desde_excel(contenido):
    with TemporaryDirectory() as carpeta:
        ruta = Path(carpeta) / "cubos.xlsx"
        ruta.write_bytes(contenido)
        fcl, lcl = cargar_excel(ruta)
    cubos = {"FCL": fcl, "LCL": lcl}
    for modalidad, cubo in cubos.items():
        if cubo.empty or not cubo.index.is_unique:
            raise DatosInvalidos(f"La hoja {modalidad} está vacía o tiene celdas repetidas.")
        volumenes = FCL_V if modalidad == "FCL" else LCL_V
        for eje, opciones in zip(("naviera", "v", "k"), (NAVIERAS, volumenes, CLASES)):
            if not cubo.index.get_level_values(eje).isin(opciones).all():
                raise DatosInvalidos(f"La hoja {modalidad} tiene valores de «{eje}» fuera del catálogo.")
        elegible = cubo["ELEGIBLE"]
        if elegible.isna().any() or not elegible.isin([True, False, 0, 1]).all():
            raise DatosInvalidos(f"La columna ELEGIBLE de {modalidad} debe usar valores booleanos o 0 y 1.")
        # Las filas excluidas por el Excel no necesitan tarifas ni capacidad.
        activos = cubo.loc[elegible.astype(bool)].drop(columns="ELEGIBLE")
        numericos = activos.apply(pd.to_numeric, errors="coerce")
        if (not np.isfinite(numericos.to_numpy(dtype=float)).all()
                or (numericos < 0).any().any()):
            raise DatosInvalidos(f"Revisa las tarifas, los días libres y la capacidad de la hoja {modalidad}.")
        if any(not pd.api.types.is_numeric_dtype(activos[col]) for col in activos):
            # El modelo consume los valores del Excel directamente; avisa si quedaron como texto.
            for columna in activos:
                if any(isinstance(valor, str) for valor in activos[columna]):
                    raise DatosInvalidos(f"Escribe los valores de «{columna}» de {modalidad} como números.")
    return cubos


def seleccionar_cubos():
    with st.sidebar:
        st.subheader("Fuente de costos")
        st.caption("Los datos generados por defecto son ilustrativos.")
        archivo = st.file_uploader(
            "Cargar un Excel de costos", type=["xlsx"],
            help="Usa el formato de datos_cubos.xlsx, con las hojas FCL y LCL.",
        )
        if archivo is None:
            return cubos_ilustrativos(), "ilustrativos", "Cubos ilustrativos"
        contenido = archivo.getvalue()
        try:
            cubos = cubos_desde_excel(contenido)
        except DatosInvalidos as error:
            st.error(str(error))
            return None, None, None
        except (KeyError, ValueError):
            st.error("Revisa que el Excel tenga las hojas FCL y LCL y las columnas de la plantilla.")
            return None, None, None
        except Exception:
            LOG.exception("No se pudo leer el archivo de cubos")
            st.error("No se pudo abrir el Excel. Comprueba que sea un .xlsx válido y vuelve a cargarlo.")
            return None, None, None
        st.success("Excel cargado")
        return cubos, sha256(contenido).hexdigest(), f"Excel · {archivo.name}"


def dinero(valor):
    return "—" if pd.isna(valor) else f"USD {valor:,.2f}"


def dias(valor):
    return f"{valor:,.0f} {'día' if valor == 1 else 'días'}"


def nombre_metodo(metodo):
    if metodo.startswith("enumeracion"):
        return "Enumeración"
    if metodo == "infactible (presupuesto/plazo)":
        return "Sin solución"
    if metodo == "sin candidatos":
        return "Sin candidatos"
    return metodo.strip()


def encabezado(cubos, metodos):
    conteos = {m: str(len(cubos[m])) if cubos is not None else "—" for m in ("FCL", "LCL")}
    metodos_texto = "".join(
        f"<small>{modalidad} · {escape(nombre_metodo(metodo))}</small>"
        for modalidad, metodo in metodos.items() if metodo
    )
    if not metodos_texto:
        metodos_texto = "<small>PuLP/CBC · respaldo por enumeración</small>"
    st.markdown(
        f'<div class="hero"><div><h1>Selección óptima de naviera</h1>'
        f'<p class="company">J&amp;R Global Logistic</p></div>'
        f'<div class="hero-meta">'
        f'<div><span>Celdas FCL</span><strong>{conteos["FCL"]}</strong></div>'
        f'<div><span>Celdas LCL</span><strong>{conteos["LCL"]}</strong></div>'
        f'<div class="method"><strong>Método de solución</strong>{metodos_texto}</div>'
        f'</div></div>',
        unsafe_allow_html=True,
    )


def rango_lcl(cbm):
    if cbm is None or not isfinite(cbm):
        return None
    try:
        return volumen_lcl(cbm)
    except ValueError:
        return None


def cotizaciones_editables(ejemplo, ayuda, prefijo):
    st.markdown("#### Cotizaciones del agente en origen")
    st.caption("Ingresa el flete total de la operación en USD. Usa + para agregar una fila y selecciona una fila para eliminarla.")
    columnas = ["naviera", "flete", "transito"]
    cotizaciones = pd.DataFrame(ejemplo["cotizaciones"], columns=columnas)
    cotizaciones["flete"] = cotizaciones["flete"].astype(float)
    return st.data_editor(
        cotizaciones, key=f"{prefijo}_cotizaciones", hide_index=True,
        num_rows="dynamic", use_container_width=True,
        column_config={
            "naviera": st.column_config.SelectboxColumn(
                "Naviera", options=NAVIERAS, required=True,
                help=ayuda.get("cotizaciones.naviera"), width="large",
            ),
            "flete": st.column_config.NumberColumn(
                "Flete total (USD)", min_value=0.0, step=0.01, format="dollar", required=True,
                help=ayuda.get("cotizaciones.flete"), width="medium",
            ),
            "transito": st.column_config.NumberColumn(
                "Tránsito (días)", min_value=0, step=1, format="%d", required=True,
                help=ayuda.get("cotizaciones.transito"), width="medium",
            ),
        },
    )


def solicitud_editable(modalidad, ejemplo, ayuda, prefijo):
    valores = {"modalidad": modalidad}

    def numero(zona, campo, etiqueta, *, entero=False, minimo=0):
        valor = int(ejemplo[campo]) if entero else float(ejemplo[campo])
        minimo_widget = minimo if entero or minimo is None else float(minimo)
        valores[campo] = zona.number_input(
            etiqueta, value=valor, min_value=minimo_widget, step=1 if entero else 0.01,
            format="%d" if entero else "%.2f", key=f"{prefijo}_{campo}",
            help=ayuda.get(campo),
        )

    def opcion(zona, campo, etiqueta, opciones):
        valores[campo] = zona.selectbox(
            etiqueta, opciones, index=opciones.index(ejemplo[campo]),
            key=f"{prefijo}_{campo}", help=ayuda.get(campo),
        )

    a, b, c = st.columns(3)
    if modalidad == "FCL":
        opcion(a, "contenedor", "Tipo de contenedor", FCL_V)
        numero(b, "contenedores", "Cantidad de contenedores", entero=True, minimo=1)
        opcion(c, "clase", "Peligrosidad", CLASES)
        a, b, c, d = st.columns(4)
        numero(a, "dias_demora", "Demora en devolver el vacío (D)", entero=True)
        numero(b, "dias_alm", "Días de almacenaje", entero=True)
        numero(c, "pmax", "Presupuesto máximo (USD)")
        numero(d, "tmax", "Plazo máximo (días)", entero=True)
    else:
        numero(a, "cbm", "Volumen (m³)", minimo=None)
        rango = rango_lcl(valores["cbm"])
        if rango:
            a.caption(f"Rango del cubo: **{rango.replace('m3', 'm³')}**")
        elif valores["cbm"] is not None:
            a.caption("Ingresa un volumen mayor que 0 y hasta 15 m³.")
        opcion(b, "clase", "Peligrosidad", CLASES)
        numero(c, "dias_alm", "Días de almacenaje", entero=True)
        a, b = st.columns(2)
        numero(a, "pmax", "Presupuesto máximo (USD)")
        numero(b, "tmax", "Plazo máximo (días)", entero=True)
    cotizaciones = cotizaciones_editables(ejemplo, ayuda, prefijo)
    return valores, cotizaciones


def validar_solicitud(valores, cotizaciones):
    if any(pd.isna(valor) for valor in valores.values()):
        raise DatosInvalidos("Completa los campos de carga, presupuesto y plazo.")
    if valores["modalidad"] == "LCL" and rango_lcl(valores["cbm"]) is None:
        raise DatosInvalidos("El volumen LCL debe ser mayor que 0 y como máximo 15 m³.")
    if not isfinite(valores["pmax"]) or valores["pmax"] < 0 or valores["tmax"] < 0:
        raise DatosInvalidos("Ingresa un presupuesto y un plazo válidos y mayores o iguales a cero.")
    if cotizaciones.empty:
        raise DatosInvalidos("Agrega al menos una cotización del agente.")
    filas = []
    for numero, fila in enumerate(cotizaciones.itertuples(index=False), start=1):
        if any(pd.isna(valor) or valor == "" for valor in fila):
            raise DatosInvalidos(f"Completa la naviera, el flete y el tránsito en la fila {numero}.")
        if fila.naviera not in NAVIERAS:
            raise DatosInvalidos(f"Selecciona una naviera del catálogo en la fila {numero}.")
        if not isfinite(fila.flete) or fila.flete < 0:
            raise DatosInvalidos(f"Ingresa un flete válido y mayor o igual a cero en la fila {numero}.")
        if not isfinite(fila.transito) or fila.transito < 0 or fila.transito % 1:
            raise DatosInvalidos(f"Ingresa un número entero de días de tránsito en la fila {numero}.")
        filas.append({"naviera": fila.naviera, "flete": float(fila.flete), "transito": int(fila.transito)})
    repetidas = [nav for nav, cantidad in Counter(f["naviera"] for f in filas).items() if cantidad > 1]
    if repetidas:
        raise DatosInvalidos(f"Deja una sola cotización por naviera. Repetidas: {', '.join(repetidas)}.")
    return {**valores, "cotizaciones": filas}


def comprobar_celdas(cubos, solicitud):
    modalidad = solicitud["modalidad"]
    volumen = solicitud["contenedor"] if modalidad == "FCL" else volumen_lcl(solicitud["cbm"])
    indice = cubos[modalidad].index
    faltantes = [c["naviera"] for c in solicitud["cotizaciones"]
                 if (c["naviera"], volumen, solicitud["clase"]) not in indice]
    if faltantes:
        clase = solicitud["clase"]
        raise DatosInvalidos(
            f"Faltan tarifas en la hoja {modalidad} para {', '.join(faltantes)} "
            f"({volumen.replace('m3', 'm³')}, clase {clase})."
        )


def etiqueta_estado(estado, elegida):
    if elegida:
        return "Elegida", "winner"
    if estado == "ok":
        return "Cumple", "viable"
    motivo = estado.removeprefix("descartada: ")
    estilo = "ineligible" if motivo in {"sin capacidad", "no acepta esta clase"} else "rejected"
    if motivo == "excede presupuesto y excede plazo":
        motivo = "excede presupuesto y plazo"
    return motivo[:1].upper() + motivo[1:], estilo


def preparar_reporte(tabla, optima):
    resultado = tabla.reindex(columns=[*COMPARATIVA, *COMPONENTES[1:]]).copy()
    resultado = resultado.sort_values("TOTAL", kind="stable", na_position="last").reset_index(drop=True)
    estados = [
        etiqueta_estado(estado, naviera == optima)
        for naviera, estado in zip(resultado["NAVIERA"], resultado["ESTADO"])
    ]
    resultado["ETIQUETA"], resultado["ESTILO"] = zip(*estados)
    return resultado


def indicadores(tabla, optima, solicitud):
    elegida = tabla.loc[tabla["NAVIERA"] == optima].iloc[0]
    # En un empate de flete, elige una referencia viable de menor costo total, si existe.
    menores = tabla.loc[tabla["FLETE"] == tabla["FLETE"].min()]
    menores_viables = menores.loc[menores["ESTADO"] == "ok"]
    menor = menores.iloc[0] if menores_viables.empty else menores_viables.iloc[0]
    viable = menor["ESTADO"] == "ok"
    costo = elegida["TOTAL"]
    holgura = solicitud["pmax"] - costo
    plazo = solicitud["tmax"] - elegida["TRANSITO"]
    porcentaje = f"{holgura / solicitud['pmax']:.1%} del presupuesto" if solicitud["pmax"] else ""
    ahorro = dinero(menor["TOTAL"] - costo) if viable else "No aplica"
    nav_menor = menor["NAVIERA"]
    if viable:
        detalle = f"Frente a {nav_menor}" if nav_menor != optima else "La elegida tiene el menor flete."
    else:
        detalle = RESTRICCIONES
    return [
        ("Costo total óptimo", dinero(costo), "Flete + costos logísticos"),
        ("Holgura de presupuesto", dinero(holgura), porcentaje),
        ("Holgura de plazo", dias(plazo), f"Límite de {dias(solicitud['tmax'])}"),
        ("Ahorro frente al menor flete", ahorro, detalle),
    ], elegida, menor


def resumen_gerencial(optima, elegida, menor, solicitud):
    if optima is None:
        return (
            f"Ninguna cotización cumple los requisitos de la operación con un presupuesto de "
            f"{dinero(solicitud['pmax'])} y un plazo máximo de {dias(solicitud['tmax'])}. "
            "La tabla muestra el motivo de descarte de cada naviera."
        )
    resumen = f"Se recomienda {optima} por {dinero(elegida['TOTAL'])}, con {dias(elegida['TRANSITO'])} de tránsito."
    naviera = menor["NAVIERA"]
    if naviera == optima:
        return f"{resumen} También ofrece el menor flete."
    estado = menor["ESTADO"].removeprefix("descartada: ")
    if estado == "excede plazo":
        return f"{resumen} {naviera} ofrece el menor flete, pero su tránsito de {dias(menor['TRANSITO'])} excede el plazo."
    if estado == "ok":
        diferencia = dinero(menor["TOTAL"] - elegida["TOTAL"])
        return f"{resumen} Frente a {naviera}, que ofrece el menor flete, ahorra {diferencia} en costo total."
    return f"{resumen} {naviera} ofrece el menor flete y se descarta porque {estado}."


def tabla_html(tabla, columnas):
    cabeceras = "".join(
        f'<th scope="col" class="{"num" if clave in MONEDA or clave == "TRANSITO" else ""}">'
        f'{escape(etiqueta)}</th>' for clave, etiqueta in columnas.items()
    )
    filas = []
    for fila in tabla.to_dict("records"):
        celdas = []
        for campo in columnas:
            valor = fila[campo]
            if campo == "NAVIERA":
                celda = f'<th scope="row">{escape(valor)}</th>'
            elif campo == "ESTADO":
                celda = f'<td><span class="pill {fila["ESTILO"]}">{escape(fila["ETIQUETA"])}</span></td>'
            elif campo in MONEDA or campo == "TRANSITO":
                texto = dinero(valor) if campo in MONEDA else dias(valor)
                celda = f'<td class="num">{texto}</td>'
            else:
                celda = f"<td>{escape(str(valor))}</td>"
            celdas.append(celda)
        filas.append(f'<tr class="{fila["ESTILO"]}">{"".join(celdas)}</tr>')
    return ('<div class="compare-wrap"><table class="compare">'
            f'<thead><tr>{cabeceras}</tr></thead><tbody>{"".join(filas)}</tbody></table></div>')


def grafico_costos(tabla, presupuesto):
    etiquetas = [
        f"{naviera} · Óptima" if estilo == "winner" else naviera
        for naviera, estilo in zip(tabla["NAVIERA"], tabla["ESTILO"])
    ]
    con_total = tabla["TOTAL"].notna()
    estilos = tabla["ESTILO"].tolist()
    viable = tabla["ESTILO"].isin(["winner", "viable"])
    metadatos = list(zip(tabla["TOTAL"].map(dinero), tabla["ETIQUETA"]))
    fig = go.Figure()
    for columna, color in zip(COMPONENTES, COLORES):
        concepto = "Flete" if columna == "FLETE" else columna
        hover = (f"<b>%{{x}}</b><br>{concepto}: USD %{{y:,.2f}}"
                 "<br>Total: %{customdata[0]}<br>%{customdata[1]}<extra></extra>")
        fig.add_bar(
            name=concepto, x=etiquetas, y=tabla[columna].where(con_total & viable).tolist(),
            marker=dict(
                color=color,
                line=dict(color=[GREEN if estilo == "winner" else "#f5f7fb" for estilo in estilos],
                          width=[1.6 if estilo == "winner" else 0.65 for estilo in estilos]),
            ),
            customdata=metadatos, hovertemplate=hover, legendgroup=columna,
        )
        if (con_total & ~viable).any():
            fig.add_bar(
                name=concepto, x=etiquetas, y=tabla[columna].where(con_total & ~viable).tolist(),
                marker=dict(color="#A3AEBB" if columna == "FLETE" else "#C4CDD7",
                            line=dict(color="#f5f7fb", width=0.65)),
                customdata=metadatos, hovertemplate=hover, legendgroup=columna, showlegend=False,
            )
    if not con_total.all():
        fig.add_scatter(
            x=[etiqueta for etiqueta, tiene in zip(etiquetas, con_total) if not tiene],
            y=[0.0] * int((~con_total).sum()), mode="markers", name="Sin costo calculable",
            marker=dict(symbol="x", size=10, color="#778597"),
            text=tabla.loc[~con_total, "ETIQUETA"].tolist(),
            hovertemplate="<b>%{x}</b><br>%{text}<extra></extra>",
        )
    fig.add_hline(
        y=presupuesto, line_dash="dash", line_color="#9B641C", line_width=1.5,
        annotation_text=f"Presupuesto · {dinero(presupuesto)}", annotation_position="top right",
        annotation_font=dict(size=12, color="#825419"),
    )
    maximo = max(presupuesto, float(tabla.loc[con_total, "TOTAL"].max()) if con_total.any() else 0, 1)
    fig.update_layout(
        barmode="stack", bargap=0.32, height=385,
        margin=dict(l=12, r=16, t=30, b=10),
        paper_bgcolor="#f5f7fb", plot_bgcolor="#ffffff",
        font=dict(family="Segoe UI, Arial, sans-serif", size=12, color=INK),
        legend=dict(orientation="h", y=-0.25, x=0, title_text=""),
        xaxis=dict(categoryorder="array", categoryarray=etiquetas, automargin=True,
                   tickangle=-22 if len(etiquetas) > 7 else 0, fixedrange=True),
        yaxis=dict(title="USD", tickformat=",.0f", gridcolor="#e7edf4",
                   range=[-0.035 * maximo, 1.13 * maximo], fixedrange=True),
    )
    return fig



def contexto_solicitud(solicitud):
    if solicitud["modalidad"] == "FCL":
        carga = f"{solicitud['contenedores']} × {solicitud['contenedor']}"
    else:
        carga = f"{solicitud['cbm']:g} m³"
    return (f"{solicitud['modalidad']} · {carga} · Clase {solicitud['clase']}  |  "
            f"Presupuesto: {dinero(solicitud['pmax'])}  |  Plazo: {dias(solicitud['tmax'])}")


@st.cache_data(show_spinner=False)
def exportar_xlsx(tabla):
    salida = BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as escritor:
        for nombre, columnas in (
            ("Comparativa", COMPARATIVA),
            ("Desglose", {**COMPARATIVA, **{c: c for c in COMPONENTES[1:]}}),
        ):
            datos = tabla[list(columnas)].copy()
            datos["ESTADO"] = tabla["ETIQUETA"]
            datos.rename(columns=columnas).to_excel(escritor, sheet_name=nombre, index=False)
            hoja = escritor.sheets[nombre]
            hoja.freeze_panes = "B2"
            hoja.auto_filter.ref = hoja.dimensions
            for j, campo in enumerate(columnas, start=1):
                letra = get_column_letter(j)
                hoja.column_dimensions[letra].width = (
                    38 if campo == "ESTADO" else 18 if campo in MONEDA or campo == "NAVIERA" else 12
                )
                celda = hoja.cell(1, j)
                celda.fill = PatternFill("solid", fgColor="1F3A5F")
                celda.font = Font(color="FFFFFF", bold=True)
                celda.alignment = Alignment(vertical="center")
                for i, estilo in enumerate(tabla["ESTILO"], start=2):
                    celda = hoja.cell(i, j)
                    if campo in MONEDA:
                        celda.number_format = '"USD " #,##0.00'
                    if estilo == "winner":
                        celda.fill = PatternFill("solid", fgColor="E3F3EA")
                        celda.font = Font(color="125D43", bold=True)
                    elif estilo in {"rejected", "ineligible"}:
                        celda.fill = PatternFill("solid", fgColor="F0F2F5")
            hoja.row_dimensions[1].height = 23
    return salida.getvalue()


@st.cache_data(show_spinner=False)
def exportar_pdf(tabla, optima, kpis, resumen, meta, fuente, metodo):
    salida = BytesIO()
    pdf = canvas.Canvas(salida, pagesize=A4)
    pdf.setTitle("Selección óptima de naviera | J&R Global Logistic")
    pdf.setAuthor("J&R Global Logistic")
    ancho, alto = A4
    margen = 36
    cuerpo = ancho - 2 * margen

    def escribir(texto, x, y, tam=10, color=INK, fuente="Helvetica", derecha=False):
        pdf.setFont(fuente, tam)
        pdf.setFillColor(HexColor(color))
        escribir_linea = pdf.drawRightString if derecha else pdf.drawString
        escribir_linea(x, y, str(texto))

    def caja(x, y, w, h, color, radio=8):
        pdf.setFillColor(HexColor(color))
        pdf.roundRect(x, y, w, h, radio, fill=1, stroke=0)

    def parrafo(texto, x, y, w, tam=10, salto=13, color=MUTED):
        for linea in simpleSplit(texto, "Helvetica", tam, w):
            escribir(linea, x, y, tam, color)
            y -= salto
        return y

    pdf.setFillColor(HexColor(NAVY))
    pdf.rect(0, alto - 111, ancho, 111, fill=1, stroke=0)
    escribir("J&R Global Logistic", margen, alto - 41, 10, "#DCE9F7")
    escribir("Selección óptima de naviera", margen, alto - 64, 23, "#FFFFFF", "Helvetica-Bold")
    escribir(meta, margen, alto - 89, 9, "#DCE9F7")
    color_tarjeta = "#E9F6EE" if optima else "#FFF4E2"
    titulo = f"Recomendación: {optima}" if optima else "Sin solución viable"
    caja(margen, alto - 177, cuerpo, 48, color_tarjeta)
    escribir(titulo, margen + 12, alto - 149, 14, INK, "Helvetica-Bold")
    if optima:
        escribir("Cumple presupuesto y plazo", margen + 12, alto - 165, 9, GREEN)

    y = parrafo(resumen, margen, alto - 198, cuerpo, 10, 13) - 6
    if kpis:
        ancho_tarjeta = (cuerpo - 18) / 4
        for j, (etiqueta, valor, nota) in enumerate(kpis):
            x = margen + j * (ancho_tarjeta + 6)
            caja(x, y - 65, ancho_tarjeta, 65, "#EEF3F9")
            escribir(etiqueta, x + 7, y - 14, 7.5, MUTED, "Helvetica-Bold")
            tam = 11 if len(valor) <= 16 else 9
            escribir(valor, x + 7, y - 33, tam, NAVY, "Helvetica-Bold")
            parrafo(nota, x + 7, y - 46, ancho_tarjeta - 14, 7.25, 8)
        y -= 86

    escribir("Comparativa de navieras", margen, y, 12, NAVY, "Helvetica-Bold")
    y -= 28
    anchos = [80, 77, 78, 78, 51, cuerpo - 364]
    posiciones = [margen + sum(anchos[:j]) for j in range(len(anchos))]
    caja(margen, y - 5, cuerpo, 20, NAVY, 4)
    for j, etiqueta in enumerate(COMPARATIVA.values()):
        derecha = 1 <= j <= 4
        x = posiciones[j] + (anchos[j] - 7 if derecha else 7)
        escribir(etiqueta, x, y + 2, 8.2, "#FFFFFF", "Helvetica-Bold", derecha)

    y -= 24
    for fila in tabla.to_dict("records"):
        estilo = fila["ESTILO"]
        fondo = {"winner": "#E9F6EE", "viable": "#FFFFFF"}.get(estilo, "#F0F2F5")
        caja(margen, y - 6, cuerpo, 17, fondo, 3)
        textos = [
            fila["NAVIERA"], dinero(fila["FLETE"]), dinero(fila["C_LOG"]), dinero(fila["TOTAL"]),
            dias(fila["TRANSITO"]), fila["ETIQUETA"],
        ]
        for j, texto in enumerate(textos):
            derecha = 1 <= j <= 4
            x = posiciones[j] + (anchos[j] - 7 if derecha else 7)
            color = GREEN if estilo == "winner" else INK
            tam = 7.2 if j == 5 else 8
            fuente_tip = "Helvetica-Bold" if estilo == "winner" else "Helvetica"
            escribir(texto, x, y, tam, color, fuente_tip, derecha)
        y -= 18

    pdf.setStrokeColor(HexColor("#DCE5EF"))
    pdf.line(margen, 54, ancho - margen, 54)
    parrafo(f"Fuente: {fuente}  |  Método: {nombre_metodo(metodo)}", margen, 41, cuerpo, 8, 9)
    pdf.showPage()
    pdf.save()
    return salida.getvalue()


def mostrar_reporte(tabla, optima, metodo, solicitud, fuente):
    st.markdown("### Reporte gerencial")
    tabla = preparar_reporte(tabla, optima)
    if optima:
        kpis, elegida, menor = indicadores(tabla, optima, solicitud)
        st.markdown(
            f'<div class="outcome"><div><span class="label">Naviera recomendada</span>'
            f'<p class="nav">{escape(optima)}</p>'
            f'<p class="detail">{dinero(elegida["TOTAL"])} · {dias(elegida["TRANSITO"])} de tránsito</p>'
            f'</div><span class="pill winner">Cumple presupuesto y plazo</span></div>',
            unsafe_allow_html=True,
        )
        tarjetas = "".join(
            f'<div class="metric"><span class="title">{escape(titulo)}</span>'
            f'<strong>{escape(valor)}</strong><small>{escape(detalle)}</small></div>'
            for titulo, valor, detalle in kpis
        )
        st.markdown(f'<div class="metrics">{tarjetas}</div>', unsafe_allow_html=True)
    else:
        kpis, elegida, menor = [], None, None
        st.markdown(
            '<div class="outcome unavailable" role="status"><div>'
            '<span class="label">Resultado de la evaluación</span><p class="nav">Sin solución viable</p>'
            '<p class="detail">Ninguna cotización cumple las condiciones de la operación.</p>'
            '</div></div>',
            unsafe_allow_html=True,
        )

    resumen = resumen_gerencial(optima, elegida, menor, solicitud)
    st.markdown(resumen)
    st.caption(f"{fuente} · {contexto_solicitud(solicitud)}")
    st.markdown("#### Composición del costo total")
    st.plotly_chart(
        grafico_costos(tabla, solicitud["pmax"]),
        use_container_width=True, config={"displayModeBar": False, "scrollZoom": False},
        theme=None, key=f"grafico_{solicitud['modalidad']}",
    )
    if tabla["TOTAL"].isna().any():
        st.caption("El gris identifica las cotizaciones descartadas. Una × indica que el modelo no calculó el costo total.")
    elif tabla["ESTILO"].eq("rejected").any():
        st.caption("El gris identifica las cotizaciones descartadas.")

    st.markdown("#### Comparativa de navieras")
    st.markdown(tabla_html(tabla, COMPARATIVA), unsafe_allow_html=True)
    with st.expander("Ver desglose detallado de costos logísticos"):
        st.caption("Importes en USD por operación. VB = documentación, TRANS = transmisión, DEMUR = demora y TIEMPOALM = almacenaje.")
        st.markdown(tabla_html(tabla, DESGLOSE), unsafe_allow_html=True)

    modalidad = solicitud["modalidad"].lower()
    pdf = exportar_pdf(tabla, optima, kpis, resumen, contexto_solicitud(solicitud), fuente, metodo)
    excel = exportar_xlsx(tabla)
    a, b, _ = st.columns([1, 1, 1.8])
    a.download_button(
        "Descargar reporte PDF", data=pdf, file_name=f"reporte_naviera_{modalidad}.pdf",
        mime="application/pdf", key=f"pdf_{modalidad}", use_container_width=True, on_click="ignore",
    )
    b.download_button(
        "Descargar tabla Excel", data=excel, file_name=f"comparativa_navieras_{modalidad}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"xlsx_{modalidad}", use_container_width=True, on_click="ignore",
    )


def vista(modalidad, cubos, fuente_id, fuente):
    ejemplo, ayuda = leer_ejemplo(modalidad)
    clave_version = f"version_{modalidad}"
    clave_reporte = f"reporte_{modalidad}"
    version = st.session_state.get(clave_version, 0)
    with st.container(border=True, key=f"solicitud_{modalidad}"):
        titulo, accion = st.columns([4, 1.45], vertical_alignment="center")
        titulo.markdown("### Solicitud FCL" if modalidad == "FCL" else "### Solicitud LCL")
        titulo.caption("Contenedor completo" if modalidad == "FCL" else "Carga consolidada")
        if accion.button("Restaurar ejemplo", key=f"restaurar_{modalidad}", use_container_width=True):
            st.session_state[clave_version] = version + 1
            st.session_state.pop(clave_reporte, None)
            st.rerun()
        valores, editable = solicitud_editable(modalidad, ejemplo, ayuda, f"{modalidad}_{version}")
        resolver = st.button(
            "Resolver", key=f"resolver_{modalidad}", type="primary",
            use_container_width=True, disabled=cubos is None,
        )
        if cubos is None:
            st.info("Corrige el Excel de costos o retíralo para usar los cubos ilustrativos.")

    if cubos is None:
        return None

    instantanea = (fuente_id, valores, editable)
    guardado = st.session_state.get(clave_reporte)
    if resolver:
        try:
            solicitud = validar_solicitud(valores, editable)
            comprobar_celdas(cubos, solicitud)
            with st.spinner("Evaluando cotizaciones…"):
                tabla, optima, metodo = evaluar(cubos, solicitud)
            guardado = (instantanea, solicitud, tabla, optima, metodo)
            st.session_state[clave_reporte] = guardado
        except DatosInvalidos as error:
            st.error(str(error))
            return None
        except Exception:
            LOG.exception("Error del modelo al evaluar %s", modalidad)
            st.error("No se pudo evaluar la solicitud. Revisa las cotizaciones y el Excel de costos.")
            return None

    if guardado is not None:
        anterior, solicitud, tabla, optima, metodo = guardado
        if anterior[0] == fuente_id and anterior[1] == valores and anterior[2].equals(editable):
            mostrar_reporte(tabla, optima, metodo, solicitud, fuente)
            return metodo
        st.info("La solicitud o la fuente de costos cambió. Pulsa Resolver para actualizar el reporte.")
    return None


def main():
    st.set_page_config(
        page_title="Selección óptima de naviera | J&R Global Logistic",
        layout="wide", initial_sidebar_state="expanded",
    )
    st.markdown(CSS, unsafe_allow_html=True)
    cubos, fuente_id, fuente = seleccionar_cubos()
    espacio_encabezado = st.empty()
    fcl, lcl = st.tabs(["FCL", "LCL"])
    with fcl:
        metodo_fcl = vista("FCL", cubos, fuente_id, fuente)
    with lcl:
        metodo_lcl = vista("LCL", cubos, fuente_id, fuente)
    with espacio_encabezado.container():
        encabezado(cubos, {"FCL": metodo_fcl, "LCL": metodo_lcl})


if __name__ == "__main__":
    main()


