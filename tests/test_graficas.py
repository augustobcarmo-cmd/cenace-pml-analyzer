"""Las gráficas se dibujan igual dentro del app.

Al importarse, Streamlit cambia la plantilla por defecto de Plotly a la suya, que no reserva
margen para las etiquetas de los ejes; con theme=None los valores de los ejes quedaban fuera
del lienzo. Estas pruebas importan Streamlit primero, como el app.
"""
from datetime import date

import pandas as pd
import plotly.io as pio
import pytest
import streamlit  # noqa: F401  (fija pio.templates.default = "streamlit")

import cenace_falso as cf
import graficas as gr
import informe

U, UU = "MXN", "MXN/MWh"


def _serie(nodo, d0, d1):
    fechas = pd.date_range(d0, d1, freq="D")
    filas = [(f, h, *cf.componentes(nodo, f.date(), h)) for f in fechas for h in range(1, 25)]
    return pd.DataFrame(filas, columns=["fecha", "hora", "pml", "pml_ene", "pml_per", "pml_cng"])


@pytest.fixture(scope="module")
def figs():
    assert pio.templates.default == "streamlit"
    dfs = {c: _serie(c, date(2024, 1, 1), date(2025, 6, 30)) for c in ("04MTS-115", "06ABC-115")}
    fichas = {c: informe.ficha(df, unidad=U) for c, df in dfs.items()}
    f = fichas["04MTS-115"]
    comp = informe.comparacion(dfs, fichas, {c: c for c in dfs}, "04MTS-115", U)
    col = gr.colores_nodos(list(dfs))
    return {
        "historia": gr.historia(f["mensual"], UU),
        "anual": gr.barras_anuales(f["anual"], "promedio", "PML promedio por año", UU),
        "componentes_mensuales": gr.componentes_mensuales(f["mensual"], UU),
        "componentes_horarios": gr.componentes_horarios(f["horario"], UU),
        "mapa_calor": gr.mapa_calor(f["mes_hora_cng"], "Congestión", UU, divergente=True),
        "perfil_horario": gr.perfil_horario(f["horario"], UU),
        "perfil_por_anio": gr.perfil_por_anio(f["horario_anual"], UU),
        "estacionalidad": gr.estacionalidad(f["estacional"], UU),
        "curva_duracion": gr.curva_duracion(f["duracion"], UU),
        "horas_bateria": gr.horas_bateria(f["bess_horas"]),
        "spread_mensual": gr.spread_mensual(f["mensual"], UU),
        "cmp_mensual": gr.lineas_nodos(comp["mensual"], col, "PML promedio mensual", UU),
        "cmp_horario": gr.lineas_nodos(comp["horario"], col, "Perfil", UU, gr.HORA_TXT, por_hora=True),
        "cmp_barras": gr.barras_nodos(comp["tabla"]["promedio"], col, "PML promedio", UU),
        "cmp_correlacion": gr.matriz_correlacion(comp["correlacion"]),
    }


def test_ejes_titulo_y_leyenda_con_margen_automatico(figs):
    for nombre, fig in figs.items():
        lay = fig.layout
        assert lay.xaxis.automargin is True and lay.yaxis.automargin is True, nombre
        assert lay.title.automargin is True and lay.title.yref == "container", nombre
        assert lay.autotypenumbers == "strict", nombre               # años «2024» como categorías
        assert "#000001" not in (lay.template.layout.colorway or ()), nombre   # no es la plantilla de Streamlit


def test_fechas_sin_meses_en_ingles_y_horas_de_1_a_24(figs):
    for nombre in ("historia", "componentes_mensuales", "spread_mensual", "cmp_mensual"):
        eje = figs[nombre].layout.xaxis
        assert [s.value for s in eje.tickformatstops] == ["%d/%m/%Y", "%m/%Y", "%Y"], nombre
        assert eje.hoverformat == "%m/%Y", nombre
    for nombre in ("componentes_horarios", "perfil_horario", "perfil_por_anio", "horas_bateria", "cmp_horario"):
        assert tuple(figs[nombre].layout.xaxis.range) == (0.5, 24.5), nombre
        assert not figs[nombre].layout.xaxis.tickformatstops, nombre
    assert figs["mapa_calor"].layout.xaxis.range is None             # eje de categorías «1»…«24»
    assert list(figs["anual"].data[0].x) == ["2024", "2025"]


def test_altura_crece_con_la_leyenda_de_muchos_nodos(figs):
    assert figs["cmp_mensual"].layout.height == 380
    df = pd.DataFrame({f"0{i}AAA-115": [1.0, 2.0] for i in range(8)}, index=[1, 2])
    fig = gr.lineas_nodos(df, gr.colores_nodos(df.columns), "Ocho nodos", UU, por_hora=True)
    assert fig.layout.height == 380 + 20 * 5
