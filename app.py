"""Aplicación Streamlit local: seguimiento de Planes de Gestión Académica UTA.

Inicio en PowerShell: streamlit run app.py
"""
from __future__ import annotations

from pathlib import Path
import re

import pandas as pd
import streamlit as st

from gestion_core import (
    ESTADOS, actualizar_actividad, calcular_semaforo, cargar_historial,
    cargar_indicadores, cargar_tareas, diagnosticar_tareas, generar_pdf_reporte,
    importar_plan, iniciar_db, listar_planes, procesar_archivo,
    resumen_global, resumen_por_objetivo, resumen_por_responsable, validar_enlace,
)

import gestion_v3 as v3
import modulos_v3 as ui

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "data" / "planes_uta.sqlite3"


@st.cache_data(show_spinner=False)
def procesar_documento_cache(data: bytes, extension: str):
    return procesar_archivo(data, extension)


def aplicar_estilos():
    st.markdown("""
    <style>
      .stApp { background: #DCDCDC; color: #111827; }
      section[data-testid="stSidebar"] { background: #19335A; }
      section[data-testid="stSidebar"] p,
      section[data-testid="stSidebar"] label,
      section[data-testid="stSidebar"] span,
      section[data-testid="stSidebar"] h1,
      section[data-testid="stSidebar"] h2,
      section[data-testid="stSidebar"] h3 {color:#FFFFFF !important;}
      div[data-testid="stMetric"] {
          background: #111827; border:1px solid #374151;
          border-radius: 10px; padding: 15px 18px;
      }
      div[data-testid="stMetric"] *,
      div[data-testid="stMetric"] label,
      div[data-testid="stMetric"] [data-testid="stMetricValue"] {
          color: #FFFFFF !important;
      }
      div[data-testid="stForm"] {
          background: #111827; border:1px solid #374151;
          border-radius: 12px; padding: 18px;
      }
      div[data-testid="stForm"] p,
      div[data-testid="stForm"] label,
      div[data-testid="stForm"] span { color: #FFFFFF !important; }
      .stButton button[kind="primary"],
      .stDownloadButton button { background:#19335A; color:white; border-color:#3B82F6; }
      .stButton button[kind="primary"]:hover,
      .stDownloadButton button:hover { background:#2563EB; color:white; }
      div[data-testid="stTabs"] button {font-weight:650;}
      div[data-testid="stDataFrame"] { background: #FFFFFF; }

      /* Contraste en alertas, campos y textos secundarios del sidebar. */
      section[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
      section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] * {
          color: #E2E8F0 !important; opacity: 1 !important;
      }
      section[data-testid="stSidebar"] input,
      section[data-testid="stSidebar"] textarea,
      section[data-testid="stSidebar"] [data-baseweb="select"] *,
      section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] *,
      section[data-testid="stSidebar"] [data-testid="stFileUploaderFile"] * {
          color: #111827 !important;
      }
      section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"],
      section[data-testid="stSidebar"] [data-testid="stFileUploaderFile"] {
          background-color: #E5E7EB !important;
      }
      section[data-testid="stSidebar"] [data-testid="stAlert"] [data-baseweb="notification"],
      div[data-testid="stForm"] [data-testid="stAlert"] [data-baseweb="notification"] {
          color: #422006 !important;
      }
      section[data-testid="stSidebar"] [data-testid="stAlert"] *,
      div[data-testid="stForm"] [data-testid="stAlert"] * {
          color: #422006 !important; opacity: 1 !important;
      }
      div[data-testid="stForm"] input,
      div[data-testid="stForm"] textarea,
      div[data-testid="stForm"] [data-baseweb="select"] * {
          color: #111827 !important;
      }
    </style>
    """, unsafe_allow_html=True)


@st.dialog("Confirmar actualización de actividad")
def confirmar_actualizacion():
    pendiente = st.session_state.get("actualizacion_pendiente")
    if not pendiente:
        st.info("No hay un cambio pendiente.")
        return
    st.write(f"**Actividad:** {pendiente['descripcion']}")
    st.write(f"**Nuevo estado:** {pendiente['estado']}")
    st.write(f"**Evidencia:** {pendiente['evidencia'] or 'No adjuntada'}")
    if pendiente["estado"] == "Completado" and not pendiente["evidencia"]:
        st.warning("La actividad se marcará como completada sin enlace de evidencia.")
    a, b = st.columns(2)
    with a:
        if st.button("Confirmar y guardar", type="primary", use_container_width=True):
            try:
                cambiado = actualizar_actividad(
                    DB_PATH, pendiente["actividad_id"], pendiente["plan_id"],
                    pendiente["estado"], pendiente["evidencia"], pendiente["observacion"]
                )
            except ValueError as exc:
                st.error(str(exc))
                return
            st.session_state.pop("actualizacion_pendiente", None)
            st.session_state["notificacion" ] = (
                "Actividad actualizada y registrada en el historial." if cambiado
                else "No hubo cambios respecto del registro anterior."
            )
            st.rerun()
    with b:
        if st.button("Cancelar", use_container_width=True):
            st.session_state.pop("actualizacion_pendiente", None)
            st.rerun()


def modulo_importacion():
    with st.sidebar.expander("Cargar nuevo plan (PDF / XLSX)", expanded=False):
        archivo = st.file_uploader("Seleccionar documento", type=["pdf", "xlsx"],
                                   accept_multiple_files=False)
        if archivo is None:
            st.caption("Primero se extraen los datos; usted confirma la importación.")
            return
        data = archivo.getvalue()
        st.caption(f"Archivo: {archivo.name} ({len(data) / 1024:.1f} KB)")
        nombre_defecto = Path(archivo.name).stem
        nombre = st.text_input("Nombre del plan / carrera", value=nombre_defecto,
                               key=f"nombre_importar_{archivo.file_id if hasattr(archivo, 'file_id') else archivo.name}")
        try:
            with st.spinner("Analizando documento..."):
                tareas, indicadores, avisos = procesar_documento_cache(data, Path(archivo.name).suffix)
        except Exception as exc:
            st.error(f"No se pudo leer el archivo: {exc}")
            return
        st.write(f"**{len(tareas)}** actividades · **{tareas['ID_Objetivo'].nunique() if not tareas.empty else 0}** objetivos")
        st.caption(f"Diccionario de indicadores: {len(indicadores)} filas")
        for aviso in avisos + diagnosticar_tareas(tareas):
            st.warning(aviso)
        if not tareas.empty:
            with st.expander("Previsualizar extracción", expanded=False):
                st.dataframe(tareas[["ID_Objetivo", "Num_Tarea", "Actividad", "Académico Responsable"]],
                             hide_index=True, use_container_width=True)
        confirmacion = st.checkbox("He revisado la extracción y deseo importar", value=False,
                                   key=f"confirmar_importacion_{archivo.name}")
        if st.button("Importar a SQLite", type="primary", use_container_width=True,
                     disabled=tareas.empty or not confirmacion):
            try:
                plan_id, nuevo = importar_plan(DB_PATH, nombre, archivo.name, data, tareas, indicadores)
            except Exception as exc:
                st.error(f"No se pudo importar: {exc}")
                return
            st.session_state["seleccionar_plan_id"] = plan_id
            st.session_state["notificacion"] = (
                "Plan importado correctamente." if nuevo else
                "El archivo ya estaba registrado; se preservaron sus avances."
            )
            st.rerun()


def modulo_portada(df):
    resumen = resumen_global(df)
    sem, icono, color, mensaje = calcular_semaforo(resumen["porcentaje"])
    c1, c2, c3, c4, c5 = st.columns(5)
    for columna, etiqueta, valor in [
        (c1, "Actividades", resumen["total"]),
        (c2, "Pendientes", resumen["pendientes"]),
        (c3, "En proceso", resumen["proceso"]),
        (c4, "Completadas", resumen["completadas"]),
        (c5, "Cumplimiento", f"{resumen['porcentaje']:.1f}%"),
    ]:
        columna.metric(etiqueta, valor)
    st.markdown(f"#### {icono} Semáforo global: <span style='color:{color}'>{sem}</span>",
                unsafe_allow_html=True)
    st.caption(mensaje)
    st.progress(min(1.0, max(0.0, resumen["porcentaje"] / 100)),
                text=f"{resumen['completadas']} de {resumen['total']} actividades completadas")
    st.info("El cumplimiento se calcula como actividades Completadas / actividades totales. "
            "Las actividades En proceso no suman cumplimiento parcial. "
            "Este semáforo mide avance, no retrasos respecto del cronograma.")
    if resumen["completadas_sin_evidencia"]:
        st.warning(f"Hay {resumen['completadas_sin_evidencia']} actividades completadas sin enlace de evidencia.")
    a, b = st.columns([1.3, 1])
    por_obj = resumen_por_objetivo(df)
    with a:
        st.subheader("Semáforo por objetivo")
        st.dataframe(por_obj, hide_index=True, use_container_width=True)
    with b:
        st.subheader("Distribución de estados")
        estados = pd.DataFrame({
            "Estado": ["Pendiente", "En proceso", "Completado"],
            "Actividades": [resumen["pendientes"], resumen["proceso"], resumen["completadas"]]
        })
        st.bar_chart(estados.set_index("Estado"), y="Actividades", horizontal=True)
    st.subheader("Cumplimiento por académico responsable")
    st.dataframe(resumen_por_responsable(df), hide_index=True, use_container_width=True)


def modulo_actividades(df, plan_id):
    a, b, c = st.columns([1.1, 1.5, 1.1])
    lista_obj = df["ID_Objetivo"].dropna().unique().tolist()
    with a:
        objetivo = st.selectbox("Objetivo", ["Todos"] + lista_obj)
    with b:
        docentes = st.multiselect("Académico responsable",
                                  sorted(df["Académico Responsable"].dropna().unique().tolist()))
    with c:
        estados = st.multiselect("Estado", list(ESTADOS))
    filtrado = df.copy()
    if objetivo != "Todos":
        filtrado = filtrado[filtrado["ID_Objetivo"] == objetivo]
    if docentes:
        filtrado = filtrado[filtrado["Académico Responsable"].isin(docentes)]
    if estados:
        filtrado = filtrado[filtrado["Estado"].isin(estados)]
    st.caption(f"Mostrando {len(filtrado)} de {len(df)} actividades")
    cols = ["ID_Objetivo", "Num_Tarea", "Actividad", "Académico Responsable",
            "Estado", "Plazos", "Mes Estimado", "Enlace de Evidencia"]
    st.dataframe(filtrado[cols], hide_index=True, use_container_width=True,
                 column_config={"Enlace de Evidencia": st.column_config.LinkColumn("Evidencia")})
    if filtrado.empty:
        st.info("No hay actividades para los filtros seleccionados.")
        return
    st.subheader("Actualizar actividad")
    labels = {
        int(r["id"]): f"{r['ID_Objetivo']} · {r['Num_Tarea']} · {str(r['Actividad'])[:90]}"
        for _, r in filtrado.iterrows()
    }
    seleccionada = st.selectbox("Seleccione una actividad", options=list(labels),
                                format_func=lambda id_actividad: labels[id_actividad])
    actual = df.loc[df["id"] == seleccionada].iloc[0]
    st.caption(f"Responsable: {actual['Académico Responsable']} | "
               f"Objetivo: {actual['Objetivo']}")
    with st.form(key=f"guardar_actividad_{seleccionada}", clear_on_submit=False):
        nuevo_estado = st.selectbox("Estado", options=list(ESTADOS),
                                    index=list(ESTADOS).index(actual["Estado"]))
        nuevo_enlace = st.text_input("Enlace de evidencia (Google Drive / OneDrive)",
                                     value=actual["Enlace de Evidencia"] or "",
                                     placeholder="https://drive.google.com/...")
        observacion = st.text_area("Observación de cambio (para historial)", max_chars=2000,
                                   placeholder="Opcional: breve justificación")
        guardar = st.form_submit_button("Revisar y guardar cambios", type="primary")
    if guardar:
        try:
            nuevo_enlace = validar_enlace(nuevo_enlace)
        except ValueError as exc:
            st.error(str(exc))
            return
        st.session_state["actualizacion_pendiente"] = {
            "actividad_id": int(seleccionada), "plan_id": int(plan_id),
            "descripcion": labels[seleccionada], "estado": nuevo_estado,
            "evidencia": nuevo_enlace, "observacion": observacion,
        }
        confirmar_actualizacion()


def modulo_indicadores(indicadores):
    st.info("El diccionario de indicadores describe metas 2025-2027. "
            "No se calcula su cumplimiento real sin registrar valores ejecutados.")
    if indicadores.empty:
        st.warning("Este plan no contiene indicadores extraídos. En PDF, el extractor actual "
                   "solo recupera objetivos, actividades y responsables.")
        return
    buscar = st.text_input("Buscar indicador por ID, nombre o definición", placeholder="Ej.: IND-3")
    vista = indicadores.copy()
    if buscar.strip():
        mask = vista.astype(str).apply(lambda col: col.str.contains(re.escape(buscar.strip()),
                                                                    case=False, regex=True)).any(axis=1)
        vista = vista[mask]
    st.dataframe(vista, hide_index=True, use_container_width=True)
    st.caption("Las metas originales no se alteran al registrar el estado de actividades.")


def modulo_reportes(df, indicadores, nombre_plan, plan_id):
    st.subheader("Informe consolidado")
    st.write("Incluye KPIs globales, semáforos por objetivo, detalle de actividades, "
             "enlaces de evidencia y, si existen, metas del diccionario de indicadores.")
    try:
        pdf_bytes = generar_pdf_reporte(nombre_plan, df, indicadores)
        st.download_button("Descargar informe PDF", pdf_bytes,
                           file_name=f"Informe_seguimiento_UTA_plan_{plan_id}.pdf",
                           mime="application/pdf", type="primary")
    except Exception as exc:
        st.error(f"No fue posible generar el informe PDF: {exc}")
    csv_bytes = df.drop(columns=["plan_id"], errors="ignore").to_csv(index=False).encode("utf-8-sig")
    st.download_button("Exportar actividades (CSV)", csv_bytes,
                       file_name=f"Actividades_UTA_plan_{plan_id}.csv", mime="text/csv")
    st.subheader("Historial de actualizaciones")
    historial = cargar_historial(DB_PATH, plan_id)
    if historial.empty:
        st.caption("Todavía no se registran modificaciones a las actividades.")
    else:
        st.dataframe(historial, hide_index=True, use_container_width=True)
        st.caption("La fecha del historial es el tiempo UTC almacenado por SQLite. "
                   "Esta versión local no identifica usuarios individuales.")


def main():
    st.set_page_config(page_title="Seguimiento de Planes de Gestión - UTA", page_icon="📊",
                       layout="wide", initial_sidebar_state="expanded")
    aplicar_estilos()
    v3.preparar(DB_PATH)
    if st.session_state.get("notificacion"):
        st.toast(st.session_state.pop("notificacion"), icon="✅")

    st.sidebar.title("Gestión Académica UTA")
    st.sidebar.caption("Planes de Gestión 2025-2027 | Aplicación local")
    ui.importar(DB_PATH)
    planes = listar_planes(DB_PATH)
    st.title("Seguimiento de Planes de Gestión Académica")
    st.caption("Universidad de Tarapacá | Carreras de pedagogía")
    if planes.empty:
        st.info("Aún no hay planes en la base de datos. Abra 'Cargar nuevo plan' "
                "en la barra lateral para importar un Excel.")
        st.warning("Antes de importar, revise la extracción de actividades y responsables, "
                   "especialmente si el origen es PDF.")
        return
    plan_ids = planes["id"].astype(int).tolist()
    preferido = st.session_state.get("seleccionar_plan_id", plan_ids[0])
    if preferido not in plan_ids:
        preferido = plan_ids[0]
    nombres = {
        int(p["id"]): f"{p['nombre']} · ID {p['id']}"
        for _, p in planes.iterrows()
    }
    plan_id = st.sidebar.selectbox("Plan activo", options=plan_ids,
                                   index=plan_ids.index(preferido),
                                   format_func=lambda pid: nombres[pid])
    st.session_state["seleccionar_plan_id"] = plan_id
    plan_row = planes.loc[planes["id"] == plan_id].iloc[0]
    nombre_plan = plan_row["nombre"]
    st.write(f"**Plan activo:** {nombre_plan} | **Documento:** {plan_row['archivo']}")
    df = cargar_tareas(DB_PATH, plan_id)
    indicadores = cargar_indicadores(DB_PATH, plan_id)
    if df.empty:
        st.error("Este plan no contiene actividades. Revise la base de datos.")
        return
    detalle = v3.detalle_plan(DB_PATH, plan_id)
    tabs = st.tabs(["Inicio", "Objetivos", "Actividades", "Indicadores", "Cronograma", "Presupuesto", "Reportes"])
    with tabs[0]: modulo_portada(df)
    with tabs[1]: ui.objetivos(df, detalle)
    with tabs[2]: modulo_actividades(df, plan_id)
    with tabs[3]: ui.indicadores(DB_PATH, plan_id, indicadores, detalle)
    with tabs[4]: ui.cronograma(DB_PATH, plan_id, df)
    with tabs[5]: ui.presupuesto(DB_PATH, plan_id, df)
    with tabs[6]:
        modulo_reportes(df, indicadores, nombre_plan, plan_id)
        ui.documentos(DB_PATH, plan_id)
    st.sidebar.divider()
    st.sidebar.caption("La base SQLite se conserva en data/planes_uta.sqlite3. "
                       "Haga respaldos periódicos de esa carpeta.")


if __name__ == "__main__":
    main()
