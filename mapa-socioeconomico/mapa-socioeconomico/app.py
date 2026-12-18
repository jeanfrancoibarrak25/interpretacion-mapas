import re
from datetime import datetime, timedelta, timezone

import pandas as pd
import streamlit as st

import informe
import mapas
import motor as m

st.set_page_config(page_title="Mapa socioeconómico y demográfico", page_icon="🗺️", layout="wide")
ss = st.session_state
if "base" not in ss:
    ss.base, ss.ver, ss.notas, ss.archivo = m.tabla_vacia(), 0, [], None


def cargar(df, notas=()):
    ss.base, ss.notas = df, list(notas)
    ss.ver += 1
    ss.pop("informe", None)


st.title("🗺️ Mapa socioeconómico y demográfico")
st.caption("Llene la tabla o suba un Excel y obtenga indicadores, índices, mapas, interpretaciones y un informe descargable.")

with st.sidebar:
    st.header("Datos del informe")
    meta = {"titulo": st.text_input("Título", "Diagnóstico demográfico y socioeconómico").strip() or "Informe",
            "ambito": st.text_input("Ámbito de estudio", placeholder="Provincia de Tacna"),
            "anio": st.text_input("Año de los datos"), "autor": st.text_input("Elaborado por"),
            "institucion": st.text_input("Institución"), "fuente": st.text_input("Fuente de los datos", placeholder="INEI, MINSA, encuesta propia")}
    st.header("Mapa")
    nivel = st.selectbox("Sus filas son", [*mapas.NIVEL, "Otras zonas (mi GeoJSON)"])
    geo, largo = [], None
    if nivel in mapas.NIVEL:
        geo, largo = mapas.limites(nivel), mapas.NIVEL[nivel][1]
    else:
        gj = st.file_uploader("GeoJSON con sus zonas", type=["geojson", "json"], help="Sin GeoJSON, las filas con latitud y longitud se dibujan como puntos.")
        if gj:
            try:
                prop = st.selectbox("Propiedad con el nombre de la zona", mapas.leer_geojson(gj.getvalue()))
                geo = mapas.leer_geojson(gj.getvalue(), prop)
            except (ValueError, KeyError, IndexError, TypeError, AttributeError) as e:
                st.error(f"No pude leer el GeoJSON. {e}")
    with st.expander("Parámetros de los índices"):
        P = m.PARAM
        par = {"anios": st.number_input("Años entre población anterior y actual", 1, 60, P["anios"])}
        st.markdown("**Pesos del IVS**")
        par["pesos"] = {c: st.number_input(c.replace(" %", ""), 0.0, 100.0, v, 5.0) for c, v in m.PESOS.items()}
        st.caption("Se reescalan para sumar 100 %.")
        st.markdown("**Rangos del IDT**")
        par["ev_min"] = st.number_input("Esperanza de vida mínima", 0.0, 60.0, P["ev_min"])
        par["ev_max"] = st.number_input("Esperanza de vida máxima", 61.0, 110.0, P["ev_max"])
        par["esc_max"] = st.number_input("Años de escolaridad máximos", 1.0, 25.0, P["esc_max"])
        par["ing_min"] = st.number_input("Ingreso mensual mínimo (S/)", 1.0, 999.0, P["ing_min"])
        par["ing_max"] = st.number_input("Ingreso mensual máximo (S/)", 1000.0, 100000.0, P["ing_max"])

t_datos, t_demo, t_socio, t_ind, t_inf = st.tabs(["1. Datos", "2. Demografía", "3. Socioeconómico", "4. Índices", "5. Informe"])

with t_datos:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Subir un Excel")
        arch = st.file_uploader("Excel o CSV", type=["xlsx", "xlsm", "csv"], label_visibility="collapsed")
        if arch and arch.file_id != ss.archivo:
            ss.archivo = arch.file_id
            try:
                cargar(*m.leer_archivo(arch.getvalue(), arch.name))
            except ValueError as e:
                st.error(str(e))
            except Exception:
                st.error("No pude abrir el archivo. Compruebe que sea un .xlsx sin contraseña, o guárdelo de nuevo desde Excel.")
        st.download_button("Descargar plantilla vacía", m.a_plantilla(m.tabla_vacia(0)), "plantilla_datos.xlsx")
    with c2:
        st.subheader("O llenar la tabla")
        with st.popover("Traer los distritos de una provincia", width="stretch"):
            G = mapas.limites("Distritos")
            dep = st.selectbox("Departamento", sorted({g["d"] for g in G}))
            prov = st.selectbox("Provincia", sorted({g["p"] for g in G if g["d"] == dep}))
            if st.button("Crear tabla", help="Reemplaza la tabla actual"):
                L = sorted((g for g in G if g["d"] == dep and g["p"] == prov), key=lambda g: g["id"])
                df = m.tabla_vacia(len(L))
                df["Ubigeo"], df["Territorio"] = [g["id"] for g in L], [g["n"].title() for g in L]
                df["Provincia"], df["Departamento"] = prov.title(), dep.title()
                cargar(df, ["Los límites incluidos no tienen algunos distritos, como los creados en los últimos años. Agregue los que falten."])
                st.rerun()
        b1, b2 = st.columns(2)
        if b1.button("Ver un ejemplo", width="stretch", help="Reemplaza la tabla actual"):
            cargar(m.ejemplo())
            st.rerun()
        if b2.button("Vaciar la tabla", width="stretch"):
            cargar(m.tabla_vacia())
            st.rerun()
    for x in ss.notas:
        st.info(x)
    conf = {c: st.column_config.NumberColumn(c, help=v[1]) for c, v in m.VARIABLES.items()}
    conf["Territorio"] = st.column_config.TextColumn("Territorio", help="Obligatorio", pinned=True)
    conf["Ubigeo"] = st.column_config.TextColumn("Ubigeo", help="Código INEI")
    tabla = st.data_editor(ss.base, key=f"ed{ss.ver}", num_rows="dynamic", width="stretch", hide_index=True, column_config=conf)
    st.caption("Una fila por territorio. Porcentajes de 0 a 100. Deje vacío lo que no tenga: se calcula lo que sea posible.")

a = m.analizar(tabla, par)
r = a["res"]
con_datos = len(r) > 0 and r.drop(columns=["Territorio", *[f"Nivel {i}" for i in m.INDICES]]).notna().any().any()
if not con_datos:
    for t in (t_demo, t_socio, t_ind, t_inf):
        t.info("Ingrese al menos un territorio con un dato en la pestaña «1. Datos», o pulse «Ver un ejemplo».")
    st.stop()

meta["ejemplo"] = m.es_ejemplo(tabla)
meta["fecha"] = datetime.now(timezone(timedelta(hours=-5))).date()
av = informe.AVISO if meta["ejemplo"] else ""
ubic, notas_mapa = mapas.ubicar(a["datos"], geo, largo)
falta = mapas.sin_mapa(a["datos"], ubic)

with t_datos:
    if av:
        st.warning("Está viendo un ejemplo: los distritos son reales, pero las cifras son inventadas.")
    for x in a["obs"]:
        st.warning(x)
    for x in notas_mapa:
        st.info("Mapa: " + x)
    if falta:
        st.info("Mapa: sin límite ni coordenadas para " + ", ".join(falta) + ". Revise el nombre o ubigeo, o escriba latitud y longitud.")


def con(cs):
    return [c for c in cs if r[c].notna().any()]


def seccion(cs, clave, cols_tabla=None):
    cs = con(cs)
    if not cs:
        st.info("No hay datos suficientes para esta sección.")
        return
    c = st.selectbox("Indicador", cs, format_func=m.etiqueta, key="s" + clave)
    izq, der = st.columns([3, 2])
    with izq:
        png = mapas.mapa(a, c, geo, ubic, meta["fuente"], av)
        if png:
            st.image(png, width="stretch")
            st.download_button("Descargar este mapa (PNG)", png, "mapa_" + re.sub(r"\W+", "_", m.norm(c)) + ".png", key="d" + clave)
        else:
            st.info("No hay territorios que se puedan ubicar en el mapa.")
    with der:
        st.markdown("**Interpretación**")
        st.write(m.interpretar(a, c).replace("$", "\\$"))
        g = mapas.barras(a, c, av)
        if g:
            st.image(g, width="stretch")
    cols = ["Territorio"] + (cols_tabla or cs)
    st.dataframe(r[cols], hide_index=True, width="stretch",
                 column_config={k: st.column_config.NumberColumn(k, format="%.3f" if k in m.INDICES else "localized") for k in cs})


with t_demo:
    seccion(m.DEMO_IND, "demo")
    g = mapas.edades(a, av)
    if g:
        st.image(g, width=760)
with t_socio:
    seccion(m.SOCIO_IND + a["extras"], "socio")
with t_ind:
    seccion(m.INDICES, "ind", [x for i in con(m.INDICES) for x in (i, f"Nivel {i}")])
    with st.expander("Cómo se calculan"):
        for x in m.metodologia(a):
            st.markdown("- " + x)

with t_inf:
    st.subheader("Hallazgos principales")
    for x in m.hallazgos(a):
        st.markdown("- " + x)
    op = con(m.DEMO_IND + m.SOCIO_IND + m.INDICES + a["extras"])
    pre = [c for c in ("Población total", "Densidad (hab/km²)", "Pobreza %", "IDT", "ICS", "IVS") if c in op]
    sel = st.multiselect("Mapas que irán en el informe", op, pre, format_func=m.etiqueta)
    firma = repr((tabla.to_csv(), par, meta, sel, nivel, len(geo), sorted(ubic.items())))
    if st.button("Generar informe", type="primary"):
        with st.spinner("Preparando Word, PDF y Excel..."):
            B = informe.bloques(a, meta, sel, geo, ubic, notas_mapa)
            ss.informe = (firma, informe.word(B, meta), informe.pdf(B, meta), informe.excel(a, B, meta))
    if "informe" in ss:
        if ss.informe[0] != firma:
            st.warning("Cambió los datos o las opciones. Genere el informe otra vez.")
        else:
            x = st.columns(3)
            x[0].download_button("⬇ Word", ss.informe[1], "informe_socioeconomico.docx", width="stretch")
            x[1].download_button("⬇ PDF", ss.informe[2], "informe_socioeconomico.pdf", width="stretch")
            x[2].download_button("⬇ Excel", ss.informe[3], "informe_socioeconomico.xlsx", width="stretch")
