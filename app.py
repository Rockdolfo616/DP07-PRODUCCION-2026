"""
app.py
======
Aplicación pública de Streamlit.

Lee exclusivamente "datos_publicos.db", generado previamente por
GENERAR_DATOS_PUBLICOS.py en el entorno institucional.

NO carga Excel, NO contiene PCTE_IDE, NO contiene ATEMED_ID y NO necesita
acceso a la base confidencial.
"""

import io
import hashlib
import tempfile
import os
import shutil
import json
import sqlite3
import zlib
import lzma
from pathlib import Path

import pandas as pd
import streamlit as st
import altair as alt

BASE = Path(__file__).resolve().parent
DB = BASE / "datos_publicos.db"

@st.cache_resource
def reconstruir_base(manifest_text):
    m = json.loads(manifest_text)
    carpeta = Path(tempfile.mkdtemp(prefix="dp07_"))
    destino = carpeta / "datos_publicos.db"
    total = hashlib.sha256()
    try:
        with destino.open("wb") as out:
            for p in m["partes"]:
                nombre = p["nombre"]
                if Path(nombre).name != nombre:
                    raise ValueError("Nombre de parte inválido")
                h = hashlib.sha256(); n = 0
                with (BASE / nombre).open("rb") as f:
                    for b in iter(lambda: f.read(1024**2), b""):
                        h.update(b); total.update(b); out.write(b); n += len(b)
                if n != p["bytes"] or h.hexdigest() != p["sha256"]:
                    raise ValueError("Parte dañada: " + nombre)
        if destino.stat().st_size != m["bytes"] or total.hexdigest() != m["sha256"]:
            raise ValueError("Base reconstruida no coincide")
        return destino
    except Exception:
        shutil.rmtree(carpeta, ignore_errors=True)
        raise


FILTROS = [
    ("Año", "anio"),
    ("Provincia", "provincia"),
    ("Cantón", "canton"),
    ("Parroquia", "parroquia"),
    ("Distrito", "distrito"),
    ("Establecimiento", "establecimiento"),
    ("Nivel de Atención", "nivel"),
]

ETNIAS_ORDEN = [
    "Afrodescendiente", "Blanco", "Indígena", "Mestizos", "Montubio",
    "Mulato", "Negro", "No Aplica", "No sabe/ no responde", "Otro"
]

st.set_page_config(
    page_title="DP El Oro - Consultas y Atenciones",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
.block-container {padding-top: 1.5rem; padding-bottom: 2rem; max-width: 1500px;}
h1, h2, h3 {color: #45417e !important; letter-spacing: -0.025em;}
section[data-testid="stSidebar"] {border-right: 1px solid #dedee8;}
div[data-testid="stMetric"] {
    border: 1px solid #dcdbe8; border-top: 4px solid #45417e;
    padding: 1rem; border-radius: 0.7rem; background: #ffffff;
    box-shadow: 0 2px 8px rgba(69,65,126,.06);
}
div[data-testid="stMetric"] [data-testid="stMetricValue"] {color: #45417e; font-weight: 650;}
div[data-testid="stMetric"] [data-testid="stMetricLabel"] {color: #39364e;}
div[data-testid="stDownloadButton"] button {border-color: #45417e;}
div[data-testid="stDownloadButton"] button:hover {color: #45417e; border-color: #45417e;}
.dp07-accent {height: 4px; background: #ffc719; border-radius: 4px; margin: .3rem 0 1rem;}
@media (prefers-color-scheme: dark) {
  h1,h2,h3 {color: #aaa6e8 !important;}
}
</style>
""", unsafe_allow_html=True)

banner = BASE / "banner_institucional.png"
if banner.is_file():
    _, centro, _ = st.columns([1, 5, 1])
    centro.image(str(banner), use_container_width=True)
st.markdown('<div class="dp07-accent"></div>', unsafe_allow_html=True)
st.title("TOTAL DE CONSULTAS Y ATENCIONES")
st.caption("Dirección Provincial de Salud de El Oro · Producción de establecimientos de salud · Fuente: PRAS")

def formato_numero(x):
    try:
        return f"{int(x):,}".replace(",", ".")
    except (ValueError, TypeError):
        return x

def estilo_tabla(df):
    return (
        df.style.format(formato_numero)
        .set_table_styles([
            {"selector": "thead th", "props": [
                ("font-weight", "bold"), ("text-align", "center"),
                ("vertical-align", "middle"), ("background-color", "#FFFFFF"),
                ("border-bottom", "1px solid #000000")
            ]},
            {"selector": "tbody th", "props": [("text-align", "left")]},
            {"selector": "tbody td", "props": [("text-align", "center")]},
            {"selector": "tbody tr:last-child th", "props": [
                ("font-weight", "bold"), ("border-top", "1px solid #000000")
            ]},
            {"selector": "tbody tr:last-child td", "props": [
                ("font-weight", "bold"), ("border-top", "1px solid #000000")
            ]},
        ])
    )

@st.cache_resource
def conexion(firma=None, ruta=None):
    db = Path(ruta) if ruta else DB
    if not db.exists():
        return None
    return sqlite3.connect(db.as_uri() + "?mode=ro", uri=True, check_same_thread=False)

def seleccionar_casillas(panel, opciones, prefijo, columnas=1):
    """Selección múltiple; Select All controla las casillas visibles."""
    claves = [prefijo + str(v) for v in opciones]
    clave_todas = prefijo + "__select_all__"
    for clave in claves:
        if clave not in st.session_state:
            st.session_state[clave] = True
    def cambiar_todas():
        for clave in claves:
            st.session_state[clave] = st.session_state[clave_todas]
    def sincronizar_todas():
        st.session_state[clave_todas] = all(st.session_state[k] for k in claves)
    if not claves:
        return []
    # Antes de crear el widget, sincronizar con las opciones disponibles.
    sincronizar_todas()
    panel.checkbox("Select All", key=clave_todas, on_change=cambiar_todas)
    contenedores = panel.columns(columnas) if columnas > 1 else [panel]
    return [v for i, (v, clave) in enumerate(zip(opciones, claves))
            if contenedores[i % columnas].checkbox(str(v), key=clave,
                                                    on_change=sincronizar_todas)]


def etiqueta_filtro(v):
    return ", ".join(json.loads(v[7:])) if isinstance(v,str) and v.startswith("@MULTI@") else v


def condicion(selecciones, hasta=None):
    partes, params = [], []
    keys = [k for _, k in FILTROS]
    if hasta is not None:
        keys = keys[:hasta]
    for k in keys:
        v = selecciones.get(k)
        if v == "Todos" or v is None:
            partes.append(f"{k} IS NULL")
        else:
            partes.append(f"{k} = ?")
            params.append(str(v))
    return " AND ".join(partes) if partes else "1=1", params

def opciones_siguiente(conn, selecciones, indice):
    _, key = FILTROS[indice]
    where, params = condicion(selecciones, hasta=indice)
    # Los campos posteriores pueden tener cualquier valor; para obtener las
    # opciones válidas basta buscar estados con el prefijo actual.
    sql = f"""
        SELECT DISTINCT {key}
        FROM estados
        WHERE {where} AND {key} IS NOT NULL AND {key} NOT LIKE '@MULTI@%'
        ORDER BY {key}
    """
    vals = [r[0] for r in conn.execute(sql, params).fetchall()]
    if key == "anio":
        vals = sorted(vals, key=lambda x: int(x))
    return vals

def cargar_resultado(conn, selecciones):
    """Compatible con V3 LZMA/XZ, V2 zlib y V1 JSON."""
    partes, params = [], []
    for _, k in FILTROS:
        v = selecciones.get(k)
        if v == "Todos" or v is None:
            partes.append(f"{k} IS NULL")
        else:
            partes.append(f"{k} = ?")
            params.append(str(v))

    where = " AND ".join(partes)
    columnas = {r[1] for r in conn.execute("PRAGMA table_info(estados)").fetchall()}

    if "resultado_blob" in columnas:
        row = conn.execute(
            "SELECT resultado_blob FROM estados WHERE " + where + " LIMIT 1",
            params
        ).fetchone()
        if not row:
            return None
        blob = bytes(row[0])
        if blob.startswith(b"REF:"):
            ref = int(blob[4:])
            blob = bytes(conn.execute("SELECT resultado_blob FROM estados WHERE id=?", (ref,)).fetchone()[0])
        if blob.startswith(b"\xfd7zXZ\x00"):
            bruto = lzma.decompress(blob, format=lzma.FORMAT_XZ)
        else:
            bruto = zlib.decompress(blob)
        return json.loads(bruto.decode("utf-8"))

    row = conn.execute(
        "SELECT resultado_json FROM estados WHERE " + where + " LIMIT 1",
        params
    ).fetchone()
    return json.loads(row[0]) if row else None

def payload_a_df(payload, index_col=None):
    if not payload:
        return pd.DataFrame()
    df = pd.DataFrame(payload["records"], columns=payload["columns"])
    if index_col and index_col in df.columns:
        df = df.set_index(index_col)
    return df

def tabla_especialidad(payload):
    df = payload_a_df(payload)
    if df.empty:
        return df
    # El generador aplana MultiIndex con "|||".
    idx = "Especialidad"
    if idx in df.columns:
        df = df.set_index(idx)
    columnas = []
    for c in df.columns:
        p = c.split("|||")
        columnas.append(tuple(p) if len(p) > 1 else (p[0], ""))
    df.columns = pd.MultiIndex.from_tuples(columnas)
    return df

def dataframe_a_excel_bytes(df, nombre_hoja="Tabla"):
    """Genera un XLSX en memoria únicamente a partir de una tabla agregada."""
    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=nombre_hoja[:31])
    salida.seek(0)
    return salida.getvalue()

def libro_completo_excel(tablas):
    """Genera un libro XLSX con todas las tablas agregadas visibles."""
    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        for nombre, df in tablas.items():
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=nombre[:31])
    salida.seek(0)
    return salida.getvalue()

def boton_descarga_excel(df, nombre_archivo, nombre_hoja, key):
    if df is not None and not df.empty:
        st.download_button(
            "⬇️ Descargar tabla en Excel",
            data=dataframe_a_excel_bytes(df, nombre_hoja),
            file_name=nombre_archivo,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=key,
        )

def mostrar_perfil(payload, nombre, numero_causas):
    st.subheader(nombre)
    base = payload_a_df(payload)
    if base.empty:
        st.info("No existen registros para los filtros y criterios seleccionados.")
        return

    if "CIE 10" in base.columns:
        base = base.set_index("CIE 10")

    numericas = ["HOMBRE", "MUJER", "TOTAL (H + M)"] + ETNIAS_ORDEN
    for c in numericas:
        if c in base.columns:
            base[c] = pd.to_numeric(base[c], errors="coerce").fillna(0)

    total_general = int(base["TOTAL (H + M)"].sum())
    top = base.head(numero_causas).copy()
    resto = base.iloc[numero_causas:]

    if not resto.empty:
        fila = {c: int(resto[c].sum()) for c in numericas}
        fila["DESCRIPCION CIE 10"] = ""
        top.loc["OTRAS CAUSAS"] = fila

    top["%"] = (
        top["TOTAL (H + M)"].astype(float) / total_general * 100
        if total_general else 0.0
    )

    salida = top.reset_index()
    salida.insert(0, "Nro", range(1, len(salida) + 1))
    mask_otras = salida["CIE 10"].eq("OTRAS CAUSAS")
    salida.loc[mask_otras, "Nro"] = pd.NA
    salida.loc[mask_otras, "DESCRIPCION CIE 10"] = ""

    fila_total = {
        "Nro": pd.NA, "CIE 10": "TOTAL GENERAL", "DESCRIPCION CIE 10": "",
        "HOMBRE": int(base["HOMBRE"].sum()),
        "MUJER": int(base["MUJER"].sum()),
        "TOTAL (H + M)": total_general,
        "%": 100.0 if total_general else 0.0,
    }
    for e in ETNIAS_ORDEN:
        fila_total[e] = int(base[e].sum())

    salida = pd.concat([salida, pd.DataFrame([fila_total])], ignore_index=True)
    orden = [
        "Nro", "CIE 10", "DESCRIPCION CIE 10",
        "HOMBRE", "MUJER", "TOTAL (H + M)", "%"
    ] + ETNIAS_ORDEN
    salida = salida[orden]

    formato = {
        "Nro": lambda x: "" if pd.isna(x) else f"{int(x)}",
        "HOMBRE": formato_numero,
        "MUJER": formato_numero,
        "TOTAL (H + M)": formato_numero,
        "%": lambda x: f"{float(x):.2f}%",
    }
    for e in ETNIAS_ORDEN:
        formato[e] = formato_numero

    sty = (
        salida.style.format(formato, na_rep="")
        .set_table_styles([
            {"selector": "thead th", "props": [
                ("font-weight", "bold"), ("text-align", "center"),
                ("vertical-align", "middle"), ("white-space", "normal"),
                ("border-bottom", "1px solid #000")
            ]},
            {"selector": "tbody td", "props": [
                ("text-align", "center"), ("vertical-align", "middle")
            ]},
            {"selector": "tbody td:nth-child(3)", "props": [("text-align", "left")]},
            {"selector": "tbody tr:last-child td", "props": [
                ("font-weight", "bold"), ("border-top", "1px solid #000")
            ]},
        ])
    )
    st.dataframe(sty, use_container_width=True, hide_index=True)
    st.download_button("⬇️ Descargar tabla en Excel", data=dataframe_a_excel_bytes(salida.set_index("Nro"), nombre), file_name=nombre.lower().replace(" ", "_") + ".xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_" + nombre)
    st.caption("Fuente: PRAS 2026")
    st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")

def meses_periodo_disponible(conn, anio):
    # Consultar el universo del año, sin filtros territoriales ni de nivel.
    general = cargar_resultado(conn, {"anio": anio})
    datos = (general or {}).get("establecimientos", {})
    meses = [int(v[0]) for v in datos.get("meses", []) if 1 <= int(v[0]) <= 12]
    return max(meses, default=0)


def mostrar_establecimientos(resultado, ultimo_mes):
    st.markdown("---")
    st.header("PRODUCCIÓN POR ESTABLECIMIENTO DE SALUD")
    datos = resultado.get("establecimientos")
    if datos is None:
        st.info("Módulo disponible al generar la nueva base.")
        return {}
    indicadores = ["Consultas", "Atenciones", "Pacientes únicos"]
    nombres = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
    if not ultimo_mes:
        st.info("No se dispone de información mensual para el período seleccionado.")
        return {}
    nombres = nombres[:ultimo_mes]
    st.caption(f"Período disponible: enero a {nombres[-1].lower()}.")
    if st.session_state.get("est_periodo") not in ["Acumulado"] + nombres:
        st.session_state["est_periodo"] = "Acumulado"
    periodo = st.selectbox("Período del módulo", ["Acumulado"] + nombres, key="est_periodo")
    mes = None if periodo == "Acumulado" else nombres.index(periodo)+1
    def elegir(total, mensual):
        return total if mes is None else next((v[1:] for v in mensual if v[0]==mes), [0,0,0])
    total = elegir(datos["total"], datos["meses"])
    tabla = pd.DataFrame([[v[0], *elegir(v[1:4], v[4])] for v in datos["filas"]], columns=["Establecimiento"]+indicadores)
    tabla = tabla.loc[tabla["Consultas"]>0].copy()
    cols = st.columns(4)
    cols[0].metric("Establecimientos con consultas", formato_numero(len(tabla)))
    for i, indicador in enumerate(indicadores):
        cols[i+1].metric(indicador, formato_numero(total[i]))
    if tabla.empty:
        st.info("No existen consultas para el período seleccionado.")
        return {}
    indicador = st.selectbox("Ordenar ranking por", indicadores, key="est_ranking")
    tabla["% de atenciones"] = tabla["Atenciones"] / total[1] * 100 if total[1] else 0.0
    tabla = tabla.sort_values([indicador,"Establecimiento"], ascending=[False,True]).reset_index(drop=True)
    tabla.index = tabla.index+1
    tabla.index.name = "Nro."
    st.subheader("Ranking de establecimientos")
    st.dataframe(tabla.style.format({**{c: formato_numero for c in indicadores}, "% de atenciones": "{:.2f}%"}), use_container_width=True)
    boton_descarga_excel(tabla,"ranking_establecimientos.xlsx","Ranking","dl_est_ranking")
    st.caption("Fuente: PRAS 2026")
    st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")
    st.caption("Denominador: atenciones únicas de la selección. Si una atención figura en varias unidades, los porcentajes pueden sumar más de 100%.")
    st.subheader("Evolución mensual por establecimiento")
    opciones = [v[0] for v in datos["filas"]]
    indice = st.selectbox("Establecimiento para evolución", list(range(len(opciones)+1)), format_func=lambda i: "Total de la selección" if i==0 else opciones[i-1], key="est_evolucion")
    mensual = datos["meses"] if indice==0 else datos["filas"][indice-1][4]
    por_mes = {v[0]: v[1:] for v in mensual}
    evolucion = pd.DataFrame([por_mes.get(i,[0,0,0]) for i in range(1,ultimo_mes+1)], index=pd.Index(nombres,name="Mes"), columns=indicadores)
    st.dataframe(evolucion.style.format(formato_numero), use_container_width=True)
    grafico_datos = evolucion.reset_index().melt(
        id_vars="Mes", var_name="Indicador", value_name="Cantidad"
    )
    grafico_datos["OrdenMes"] = grafico_datos["Mes"].map(
        {mes: i for i, mes in enumerate(nombres, start=1)}
    )
    grafico = alt.Chart(grafico_datos).mark_line(point=True).encode(
        x=alt.X("Mes:O", sort=list(nombres), axis=alt.Axis(labelAngle=0), title="Mes"),
        y=alt.Y("Cantidad:Q", title="Cantidad"),
        color=alt.Color("Indicador:N", title="Indicador", scale=alt.Scale(domain=indicadores, range=["#45417e", "#1675a9", "#c23845"]), legend=alt.Legend(orient="bottom")),
        order=alt.Order("OrdenMes:Q"),
        tooltip=["Mes:O", "Indicador:N", alt.Tooltip("Cantidad:Q", format=",d")],
    )
    grafico = grafico.properties(height=340).configure_view(stroke=None).configure_axis(gridColor="#e5e7eb")
    st.altair_chart(grafico, use_container_width=True)
    boton_descarga_excel(evolucion,"evolucion_establecimientos.xlsx","Evolución","dl_est_evolucion")
    st.caption("Fuente: PRAS 2026")
    st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")
    resumen = pd.DataFrame([total],columns=indicadores,index=pd.Index(["Total de la selección"],name="Universo"))
    return {"Ranking establecimientos":tabla,"Evolucion establecimiento":evolucion,"Total establecimientos":resumen}


manifest = BASE / "datos_publicos.manifest.json"
if manifest.exists():
    try:
        DB = reconstruir_base(manifest.read_text(encoding="utf-8"))
    except Exception as exc:
        st.error(f"No se pudo reconstruir la base: {exc}")
        st.stop()
conn = conexion((DB.stat().st_mtime_ns, DB.stat().st_size) if DB.exists() else None, str(DB))
if conn is None:
    st.error(
        "No se encontró datos_publicos.db. Ejecute GENERAR_DATOS_PUBLICOS.py "
        "en el equipo institucional y publique únicamente el archivo agregado resultante."
    )
    st.stop()

# ---------------------------------------------------------------------
# FILTROS EN CASCADA
# ---------------------------------------------------------------------
st.sidebar.title("Filtros de análisis")
st.sidebar.caption("Seleccione el ámbito territorial y nivel de atención.")
selecciones = {}
for i, (etiqueta, key) in enumerate(FILTROS):
    vals = opciones_siguiente(conn, selecciones, i)
    if key != "nivel":
        selecciones[key] = st.sidebar.selectbox(etiqueta, ["Todos"] + vals, key=f"f_{key}")
        continue
    with st.sidebar.expander("Nivel de Atención", expanded=False) as panel_nivel:
        elegidos = seleccionar_casillas(panel_nivel, vals, "nivel_check_")
    if not elegidos and vals:
        st.info("Seleccione al menos un nivel de atención.")
        st.stop()
    selecciones[key] = "Todos" if elegidos == vals else elegidos[0] if len(elegidos)==1 else "@MULTI@" + json.dumps(elegidos, ensure_ascii=False, separators=(",", ":"))

resultado = cargar_resultado(conn, selecciones)
if resultado is None:
    st.warning("No existen resultados precalculados para los filtros seleccionados.")
    st.stop()

st.sidebar.caption(f"Registros seleccionados: {formato_numero(resultado['registros'])}")
with st.sidebar.expander("Filtros aplicados"):
    for etiqueta, key in FILTROS:
        st.write(f"**{etiqueta}:** {etiqueta_filtro(selecciones[key])}")

# ---------------------------------------------------------------------
# RESUMEN GENERAL
# ---------------------------------------------------------------------
ultimo_mes = meses_periodo_disponible(conn, selecciones["anio"])
nombres_periodo = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
anios = opciones_siguiente(conn, {}, 0)
anio_visible = selecciones["anio"] if selecciones["anio"] != "Todos" else (anios[0] if len(anios) == 1 else "")
if ultimo_mes and anio_visible:
    st.caption(f"Período disponible: enero – {nombres_periodo[ultimo_mes-1]} de {anio_visible}" if ultimo_mes > 1 else f"Período disponible: enero de {anio_visible}")
try:
    fila_fecha = conn.execute("SELECT valor FROM metadata WHERE clave = ?", ("generado_en",)).fetchone()
    if fila_fecha:
        fecha = pd.to_datetime(fila_fecha[0], errors="coerce")
        if pd.notna(fecha):
            st.caption(f"Base generada: {fecha:%d/%m/%Y}")
except sqlite3.Error:
    pass
st.subheader("RESUMEN GENERAL")
c1, c2, c3 = st.columns(3)
c1.metric("Total de Consultas", formato_numero(resultado["total_consultas"]))
c2.metric("Total de Atenciones", formato_numero(resultado["total_atenciones"]))
total_est = (resultado.get("establecimientos") or {}).get("total", [])
c3.metric("Pacientes únicos con consulta", formato_numero(total_est[2]) if len(total_est) >= 3 else "No disponible")
st.caption("Pacientes únicos: personas con consulta registrada, deduplicadas en la selección completa; no es la suma de los meses.")

activos = [
    f"{etiqueta}: {etiqueta_filtro(selecciones[key])}"
    for etiqueta, key in FILTROS if selecciones[key] != "Todos"
]
if activos:
    st.caption(" | ".join(activos))

# ---------------------------------------------------------------------
# TABLAS
# ---------------------------------------------------------------------
st.markdown("---")
st.subheader("Total de consultas y atenciones por Especialidad")
tabla_esp = tabla_especialidad(resultado["especialidad"])
opciones_esp = [x for x in tabla_esp.index if x != "Total general"]
with st.expander("Seleccionar especialidades", expanded=False) as panel_esp:
    seleccion_esp = seleccionar_casillas(panel_esp, opciones_esp, "esp_check_", columnas=3)
if seleccion_esp != opciones_esp:
    if "patrones_especialidad" not in resultado:
        st.warning("Actualice la base para recalcular atenciones únicas por especialidades seleccionadas.")
    else:
        tabla_esp = tabla_esp.loc[seleccion_esp].copy()
        total_esp = tabla_esp.sum(axis=0)
        elegidas = set(seleccion_esp)
        total_esp[("Total", "Atenciones")] = sum(n for grupo,n in resultado["patrones_especialidad"] if elegidas.intersection(grupo))
        tabla_esp.loc["Total general"] = total_esp
        tabla_esp = tabla_esp.astype(int)
st.dataframe(estilo_tabla(tabla_esp), use_container_width=True)
boton_descarga_excel(tabla_esp, "consultas_atenciones_especialidad.xlsx", "Especialidad", "dl_esp")
st.caption("Fuente: PRAS 2026")
st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")

st.markdown("---")
st.subheader("Total de Atenciones por Nivel de Atención y Mes")
tabla_nivel = payload_a_df(resultado["nivel_mes"], "Nivel de Atención")
st.dataframe(estilo_tabla(tabla_nivel).set_properties(subset=["Total"], **{"font-weight": "bold"}), use_container_width=True)
boton_descarga_excel(tabla_nivel, "atenciones_nivel_mes.xlsx", "Nivel por mes", "dl_nivel")
st.caption("Fuente: PRAS 2026")
st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")

st.markdown("---")
st.subheader("Total de Atenciones por Nacionalidad y Mes")
tabla_nac = payload_a_df(resultado["nacionalidad_mes"], "Nacionalidad")
st.dataframe(estilo_tabla(tabla_nac).set_properties(subset=["Total"], **{"font-weight": "bold"}), use_container_width=True)
boton_descarga_excel(tabla_nac, "atenciones_nacionalidad_mes.xlsx", "Nacionalidad por mes", "dl_nac")
st.caption("Fuente: PRAS 2026")
st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")

st.markdown("---")
st.subheader("Total de Atenciones por Cantón y Mes")
tabla_canton = payload_a_df(resultado["canton_mes"], "Cantón")
st.dataframe(estilo_tabla(tabla_canton).set_properties(subset=["Total"], **{"font-weight": "bold"}), use_container_width=True)
boton_descarga_excel(tabla_canton, "atenciones_canton_mes.xlsx", "Cantón por mes", "dl_canton")
st.caption("Fuente: PRAS 2026")
st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")

st.markdown("---")
st.subheader("Numero de Embarazadas")
emb = payload_a_df(resultado["embarazadas"], "Cantón")
if emb.empty:
    st.info("No existen registros de embarazadas para los filtros seleccionados.")
else:
    st.dataframe(
        estilo_tabla(emb).set_properties(subset=["Total"], **{"font-weight": "bold"}),
        use_container_width=True
    )
    boton_descarga_excel(emb, "numero_embarazadas.xlsx", "Embarazadas", "dl_emb")
    st.caption("Fuente: PRAS 2026")
    st.caption("Elaborado: Unidad Provincial de Estadística y Análisis de la Información del Sistema Nacional de Salud")

st.markdown("---")
tablas_establecimientos = mostrar_establecimientos(
    resultado, ultimo_mes
)
st.markdown("---")
st.subheader("DESCARGA DE RESULTADOS AGREGADOS")
tablas_exportar = {
    "Especialidad": tabla_esp,
    "Nivel_mes": tabla_nivel,
    "Nacionalidad_mes": tabla_nac,
    "Canton_mes": tabla_canton,
}
if not emb.empty:
    tablas_exportar["Embarazadas"] = emb
tablas_exportar.update(tablas_establecimientos)

st.download_button(
    "📥 Descargar tablas principales en un solo Excel",
    data=libro_completo_excel(tablas_exportar),
    file_name="DP07_resultados_agregados.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="dl_todo",
)
# ---------------------------------------------------------------------
# PERFILES DE MORBILIDAD
# ---------------------------------------------------------------------
st.markdown("---")
st.header("PERFILES DE MORBILIDAD")
numero_causas = st.selectbox(
    "Filtro", [10, 20, 30], index=0,
    format_func=lambda x: f"{x} Primeras Causas",
    key="numero_causas_morbilidad"
)
mostrar_perfil(resultado["perfil_general"], "PERFIL DE MORBILIDAD GENERAL", numero_causas)
mostrar_perfil(resultado["perfil_materno"], "PERFIL DE MORBILIDAD MATERNO", numero_causas)
mostrar_perfil(resultado["perfil_mental"], "PERFIL DE MORBILIDAD SALUD MENTAL", numero_causas)
mostrar_perfil(resultado["perfil_odontologico"], "PERFIL DE MORBILIDAD ODONTOLOGICO", numero_causas)

st.markdown("---")
st.caption(
    "Fuente: PRAS 2026 | Elaborado: Unidad Provincial de Estadística y Análisis "
    "de la Información del Sistema Nacional de Salud."
)

# Pie institucional extraído de la hoja membretada oficial.
pie = BASE / "pie_institucional.png"
if pie.is_file():
    st.image(str(pie), width=340)
st.caption("Dashboard de producción en salud · DP07 · Ministerio de Salud Pública")
