import re
from pathlib import Path

import pandas as pd
import streamlit as st

from gestion_v3 import leer_excel, guardar_excel, guardar_documento, tabla, ejecutar
from gestion_core import listar_planes, validar_enlace, resumen_global, ESTADOS

MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']


def _caja_info(titulo: str, cuerpo: str, color_borde: str = '#19335A'):
    st.markdown(
        f"""
        <div style='background:#FFFFFF;border-left:6px solid {color_borde};padding:14px 16px;border-radius:8px;margin:4px 0 12px 0;'>
          <div style='font-weight:700;color:#111827;margin-bottom:6px;'>{titulo}</div>
          <div style='color:#374151;line-height:1.45;'>{cuerpo}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def importar(db):
    with st.sidebar.expander('Cargar o actualizar plan Excel', expanded=False):
        st.caption('Use el Excel como fuente principal. Si el plan ya existe, el sistema actualizará sus datos y conservará los avances registrados.')
        f = st.file_uploader('Archivo principal (.xlsx)', type=['xlsx'])
        if not f:
            return

        try:
            tareas, ind, avisos, detalle = leer_excel(f.getvalue())
        except Exception as e:
            st.error(str(e))
            return

        c1, c2, c3 = st.columns(3)
        c1.metric('Objetivos', int(tareas.ID_Objetivo.nunique()) if not tareas.empty else 0)
        c2.metric('Actividades', int(len(tareas)))
        c3.metric('Indicadores', int(len(ind)))

        planes = listar_planes(db)
        primera_carga = planes.empty
        nombre_sugerido = Path(f.name).stem

        if primera_carga:
            st.info('Esta es la primera carga del sistema. Se creará el plan base para seguimiento.')
            nombre = st.text_input('Nombre visible del plan', value=nombre_sugerido)
            plan_destino = None
        else:
            opciones = {int(r.id): f"{r.nombre} (ID {r.id})" for r in planes.itertuples()}
            predeterminado = next(iter(opciones))
            plan_destino = st.selectbox('Plan que se actualizará', list(opciones), format_func=opciones.get, index=0)
            nombre = opciones[plan_destino].split(' (ID ')[0]
            st.success('Modo seguimiento: se actualizará el plan seleccionado y se conservarán estados, evidencias, gastos y mediciones ya registradas.')
            with st.expander('Opciones avanzadas', expanded=False):
                st.caption('Solo use esta opción si realmente corresponde a otra carrera o a otro plan distinto.')
                crear_nuevo = st.checkbox('Crear un plan separado en vez de actualizar el existente', value=False)
                if crear_nuevo:
                    nombre = st.text_input('Nombre del nuevo plan', value=nombre_sugerido, key='nombre_nuevo_plan')
                    plan_destino = None

        for a in avisos:
            st.warning(a)

        with st.expander('Vista previa de actividades e indicadores', expanded=False):
            st.dataframe(
                tareas[['ID_Objetivo', 'Num_Tarea', 'Actividad', 'Académico Responsable']],
                hide_index=True,
                use_container_width=True,
            )
            if not ind.empty:
                st.dataframe(ind, hide_index=True, use_container_width=True)

        ok = st.checkbox('He revisado la extracción y autorizo la importación / actualización')
        disabled = (not ok) or tareas.empty or (not str(nombre).strip())
        etiqueta = 'Crear plan base' if primera_carga and plan_destino is None else 'Actualizar plan con Excel'
        if st.button(etiqueta, disabled=disabled, use_container_width=True, type='primary'):
            try:
                pid = guardar_excel(db, nombre.strip(), f.name, f.getvalue(), tareas, ind, detalle, plan_destino)
            except Exception as e:
                st.error(str(e))
                return
            st.session_state['seleccionar_plan_id'] = pid
            st.session_state['notificacion'] = 'Plan actualizado desde Excel. Se conservaron los avances previamente registrados.'
            st.rerun()


def objetivos(df, detalle):
    _caja_info(
        'Qué muestra esta pestaña',
        'Cada objetivo operativo del plan se presenta con su responsable, nivel de cumplimiento y alineación institucional. '
        'Los códigos se explican así: <b>CNA</b> = Comisión Nacional de Acreditación; '
        '<b>SDE</b> = Sistema de Dirección Estratégica; <b>PDE</b> = Plan de Desarrollo Estratégico de la FEH.'
    )

    opciones_obj = sorted(df.ID_Objetivo.dropna().unique().tolist(), key=lambda x: int(str(x).split('-')[-1]))
    obj = st.selectbox('Seleccione un objetivo', opciones_obj, key='obj_detalle')
    d = df[df.ID_Objetivo == obj].copy()
    fila = d.iloc[0]
    r = resumen_global(d)

    c1, c2, c3 = st.columns([1.6, 1, 1])
    with c1:
        st.subheader(str(fila.Objetivo))
        st.write(f"**Responsable principal:** {fila['Académico Responsable']}")
    with c2:
        st.metric('Actividades del objetivo', len(d))
    with c3:
        st.metric('Cumplimiento', f"{r['porcentaje']:.1f}%")
    st.progress(max(0.0, min(1.0, r['porcentaje'] / 100)))

    info = detalle.get('objetivos', {}).get(obj, {})
    ca, cb, cc = st.columns(3)
    with ca:
        _caja_info('CNA', info.get('CNA') or 'Sin información disponible', '#0F766E')
    with cb:
        _caja_info('SDE', info.get('SDE') or 'Sin información disponible', '#1D4ED8')
    with cc:
        _caja_info('PDE', info.get('PDE') or 'Sin información disponible', '#7C3AED')

    st.markdown('#### Actividades asociadas')
    actividades = d[['Num_Tarea', 'Actividad', 'Estado', 'Enlace de Evidencia']].copy()
    actividades = actividades.rename(columns={
        'Num_Tarea': 'N°',
        'Actividad': 'Actividad',
        'Estado': 'Estado',
        'Enlace de Evidencia': 'Evidencia'
    })
    st.dataframe(
        actividades,
        hide_index=True,
        use_container_width=True,
        column_config={'Evidencia': st.column_config.LinkColumn('Evidencia')}
    )


def indicadores(db, pid, ind, detalle):
    if ind.empty:
        st.info('Importe el Excel para obtener el diccionario de indicadores.')
        return

    _caja_info(
        'Cómo usar esta pestaña',
        '1) Seleccione un indicador. 2) Revise su definición y sus metas. 3) Elija el año que desea informar. '
        '4) Ingrese el resultado real observado en ese año. 5) Si existe, adjunte un enlace de evidencia. '
        'Las metas del plan son referenciales; aquí usted registra el valor real alcanzado.'
    )
    st.caption('Esta pestaña no mide avance de actividades. Sirve para registrar resultados reales de los indicadores del plan.')
    st.warning('Las unidades del Excel original se conservan tal como fueron definidas. Si detecta una diferencia entre PDF y Excel, debe validarse con la carrera antes de interpretar el dato.')

    ident = st.selectbox(
        'Indicador',
        ind['ID Indicador'].tolist(),
        format_func=lambda x: f"{x} · {ind.loc[ind['ID Indicador'] == x, 'Indicador'].iloc[0]}"
    )

    r = ind[ind['ID Indicador'] == ident].iloc[0]
    meta = detalle.get('indicadores', {}).get(ident, {})
    unidad = str(r.get('Unidad', '') or '').strip()
    frecuencia = str(r.get('Frecuencia', '') or '').strip() or 'No especificada'

    st.markdown(f"### {r['Indicador']}")
    c1, c2 = st.columns([1.2, 1])
    with c1:
        st.write(f"**Objetivo asociado:** {meta.get('Objetivo', 'Sin asignar')}")
        st.write(f"**Fuente del dato:** {meta.get('Fuente', 'Sin especificar')}")
        st.write(f"**Definición:** {r['Definición']}")
    with c2:
        _caja_info('Lectura rápida',
                   f"<b>Unidad:</b> {unidad or 'Sin especificar'}<br>"
                   f"<b>Frecuencia:</b> {frecuencia}<br>"
                   f"<b>Fórmula:</b> {r['Fórmula']}", '#19335A')

    metas_df = pd.DataFrame([{
        'Base 2024': r['Base 2024'],
        'Meta 2025': r['Meta 2025'],
        'Meta 2026': r['Meta 2026'],
        'Meta 2027': r['Meta 2027'],
    }])
    st.markdown('#### Metas del plan')
    st.dataframe(metas_df, hide_index=True, use_container_width=True)

    anio = st.selectbox('Año que desea reportar', [2025, 2026, 2027], key='anio_ind')
    d = tabla(db, 'SELECT * FROM mediciones WHERE plan_id=? AND indicador=? AND anio=?', (pid, ident, anio))
    registrado = None if d.empty else d.iloc[0]

    mc1, mc2 = st.columns(2)
    with mc1:
        st.metric('Resultado registrado', 'Sin medición' if registrado is None else str(registrado.valor))
    with mc2:
        st.metric('Evidencia asociada', 'No registrada' if registrado is None or not str(registrado.evidencia or '').strip() else 'Registrada')

    ejemplo = 'Ejemplo: 75' if '%' in unidad else 'Ejemplo: 96.4'
    ayuda = 'Ingrese el valor real observado en la unidad declarada por el indicador. '
    if '%' in unidad:
        ayuda += 'Si el indicador está en porcentaje, escriba el valor en escala 0 a 100.'
    else:
        ayuda += f'Use la unidad indicada: {unidad or "según diccionario"}.'

    with st.form(f'med_{pid}_{ident}_{anio}'):
        st.markdown('#### Registrar o actualizar medición')
        valor = st.text_input(
            'Resultado real observado',
            value=str(registrado.valor) if registrado is not None else '',
            placeholder=ejemplo,
            help=ayuda
        )
        evidencia = st.text_input(
            'Enlace de evidencia (opcional)',
            value=registrado.evidencia if registrado is not None else '',
            placeholder='https://drive.google.com/...'
        )
        guardar = st.form_submit_button('Guardar medición', type='primary')
        if guardar:
            try:
                n = float(valor.replace(',', '.'))
                url = validar_enlace(evidencia)
                ejecutar(
                    db,
                    'INSERT OR REPLACE INTO mediciones(plan_id,indicador,anio,valor,evidencia) VALUES (?,?,?,?,?)',
                    (pid, ident, anio, n, url),
                )
                st.success('Medición guardada correctamente.')
                st.rerun()
            except ValueError:
                st.error('Ingrese un valor numérico válido. Si agrega evidencia, el enlace debe ser válido.')

    with st.expander('Diccionario completo del plan', expanded=False):
        st.dataframe(ind, hide_index=True, use_container_width=True)
    with st.expander('Valores originales del Excel', expanded=False):
        st.json(meta.get('Valores originales', {}))


def _cronograma_visual(df: pd.DataFrame):
    registros = []
    for _, r in df.iterrows():
        m = str(r['Mes Estimado']).lower()
        meses = [x for x in MESES if re.search(r'\b' + x.lower() + r'\b', m)]
        fila = {
            'Objetivo': r['ID_Objetivo'],
            'Actividad': f"ACT-{r['Num_Tarea']}",
            'Detalle': r['Actividad'],
            'Frecuencia': r['Plazos'] or '',
        }
        for x in MESES:
            fila[x[:3].upper()] = '■' if x in meses else ''
        registros.append(fila)
    tabla_crono = pd.DataFrame(registros)
    meses_cols = [x[:3].upper() for x in MESES]
    styled = tabla_crono.style.map(
        lambda v: 'background-color:#1D4ED8;color:white;font-weight:700;text-align:center;border-radius:4px;' if v == '■' else 'background-color:#F3F4F6;color:#9CA3AF;text-align:center;',
        subset=meses_cols,
    ).set_properties(**{
        'background-color': 'white',
        'color': '#111827',
        'border-color': '#E5E7EB'
    })
    return styled


def cronograma(db, pid, df):
    _caja_info(
        'Qué muestra esta pestaña',
        'Aquí se visualiza la planificación temporal original de las actividades del plan. '
        'Los cuadros azules indican los meses programados en el Excel. Debajo de ese cronograma puede registrar el seguimiento por período.'
    )
    st.markdown('#### Cronograma visual del plan')
    st.caption('Leyenda: ■ = mes programado en el plan original')
    st.dataframe(_cronograma_visual(df), hide_index=True, use_container_width=True, height=460)

    st.markdown('#### Seguimiento por período')
    st.caption('Use esta sección solo si desea registrar el estado de una actividad en un mes, semestre o año específico.')
    labels = {int(r.id): f'{r.ID_Objetivo} / ACT-{r.Num_Tarea}' for r in df.itertuples()}
    c1, c2, c3 = st.columns(3)
    with c1:
        aid = st.selectbox('Actividad', list(labels), format_func=labels.get)
    with c2:
        anio = st.selectbox('Año', [2025, 2026, 2027], key='anio_crono')
    with c3:
        periodo = st.selectbox('Período', MESES + ['Primer semestre', 'Segundo semestre', 'Anual'])
    d = tabla(
        db,
        'SELECT * FROM seguimiento_periodo WHERE plan_id=? AND actividad_id=? AND anio=? AND periodo=?',
        (pid, aid, anio, periodo),
    )
    with st.form(f'periodo_{pid}_{aid}_{anio}_{periodo}'):
        estado = st.selectbox('Estado del período', ESTADOS, index=ESTADOS.index(d.iloc[0].estado) if not d.empty else 0)
        ev = st.text_input('Evidencia del período (opcional)', value=d.iloc[0].evidencia if not d.empty else '')
        if st.form_submit_button('Guardar seguimiento del período', type='primary'):
            try:
                ejecutar(db, 'INSERT OR REPLACE INTO seguimiento_periodo VALUES (?,?,?,?,?,?)', (pid, aid, anio, periodo, estado, validar_enlace(ev)))
                st.success('Seguimiento del período guardado.')
                st.rerun()
            except ValueError as e:
                st.error(str(e))
    st.dataframe(
        tabla(db, 'SELECT actividad_id,anio,periodo,estado,evidencia FROM seguimiento_periodo WHERE plan_id=?', (pid,)),
        hide_index=True,
        use_container_width=True,
    )


def presupuesto(db, pid, df):
    d = tabla(db, 'SELECT actividad_id AS id,monto FROM gastos WHERE plan_id=?', (pid,))
    v = df.merge(d, on='id', how='left')
    total = v.Presupuesto.sum()
    registrado = v.monto.sum()
    a, b, c = st.columns(3)
    a.metric('Planificado CLP', f'${total:,.0f}')
    b.metric('Ejecutado registrado CLP', f'${registrado:,.0f}')
    c.metric('Actividades con gasto informado', f'{v.monto.notna().sum()}/{len(v)}')
    st.caption('El gasto ejecutado se registra manualmente. Si una actividad no tiene monto informado, no puede inferirse el saldo real del plan.')
    st.bar_chart(v.groupby('ID_Objetivo').Presupuesto.sum())
    st.dataframe(v[['ID_Objetivo', 'Num_Tarea', 'Presupuesto', 'monto']], hide_index=True, use_container_width=True)
    labels = {int(r.id): f'{r.ID_Objetivo} / ACT-{r.Num_Tarea}' for r in df.itertuples()}
    aid = st.selectbox('Actividad presupuestaria', list(labels), format_func=labels.get)
    actual = v.loc[v.id == aid, 'monto'].iloc[0]
    with st.form(f'gasto_{pid}_{aid}'):
        n = st.number_input('Gasto acumulado CLP', min_value=0.0, value=float(actual) if pd.notna(actual) else 0.0, step=1000.0)
        if st.form_submit_button('Guardar gasto', type='primary'):
            ejecutar(db, 'INSERT OR REPLACE INTO gastos VALUES (?,?,?)', (pid, aid, n))
            st.success('Gasto actualizado.')
            st.rerun()


def documentos(db, pid):
    f = st.file_uploader('Adjuntar PDF institucional como respaldo', type=['pdf'], key='respaldo_pdf')
    if f and st.button('Guardar PDF de respaldo'):
        guardar_documento(db, pid, f.name, f.getvalue())
        st.success('Documento adjuntado.')
    for r in tabla(db, 'SELECT nombre,sha,contenido FROM documentos WHERE plan_id=?', (pid,)).itertuples():
        st.download_button(r.nombre, bytes(r.contenido), file_name=r.nombre, key='doc_' + r.sha)
    for nombre, sql in [
        ('Mediciones', 'SELECT * FROM mediciones WHERE plan_id=?'),
        ('Gastos', 'SELECT * FROM gastos WHERE plan_id=?'),
        ('Períodos', 'SELECT * FROM seguimiento_periodo WHERE plan_id=?')
    ]:
        st.download_button('Exportar ' + nombre, tabla(db, sql, (pid,)).to_csv(index=False).encode('utf-8-sig'), file_name=nombre + '.csv', mime='text/csv')
