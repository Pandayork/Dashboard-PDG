"""Extensiones compatibles con la base SQLite de v2."""
import json, hashlib, re, math
from io import BytesIO
from openpyxl import load_workbook
import pandas as pd
from gestion_core import conectar, iniciar_db, importar_plan, parse_excel_plan, normalizar_objetivo, texto, _clave_fuente, INDICADORES_COLUMNAS

def preparar(db):
    iniciar_db(db)
    with conectar(db) as c:
        c.executescript('''CREATE TABLE IF NOT EXISTS detalle_plan(plan_id INTEGER PRIMARY KEY REFERENCES planes(id), contenido TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS documentos(plan_id INTEGER REFERENCES planes(id), nombre TEXT, sha TEXT, contenido BLOB, PRIMARY KEY(plan_id,sha));
        CREATE TABLE IF NOT EXISTS mediciones(plan_id INTEGER REFERENCES planes(id), indicador TEXT, anio INTEGER, valor REAL, evidencia TEXT, fecha TEXT DEFAULT CURRENT_TIMESTAMP, PRIMARY KEY(plan_id,indicador,anio));
        CREATE TABLE IF NOT EXISTS gastos(plan_id INTEGER REFERENCES planes(id), actividad_id INTEGER REFERENCES actividades(id), monto REAL, PRIMARY KEY(plan_id,actividad_id));
        CREATE TABLE IF NOT EXISTS seguimiento_periodo(plan_id INTEGER REFERENCES planes(id), actividad_id INTEGER REFERENCES actividades(id), anio INTEGER, periodo TEXT, estado TEXT, evidencia TEXT, PRIMARY KEY(plan_id,actividad_id,anio,periodo));''')

def leer_excel(data):
    tareas, ind, avisos = parse_excel_plan(data)
    w=load_workbook(BytesIO(data),data_only=True)
    objetivos={}; info={}; obj=None
    for r in w['OBJCRIACTPLA'].iter_rows():
        k=normalizar_objetivo(r[0].value)
        if k:
            obj=k; objetivos[obj]={n:texto(r[i].value) for i,n in [(2,'CNA'),(3,'SDE'),(4,'PDE')]}
    if 'OBJINDMET' in w:
        obj=None
        for r in w['OBJINDMET'].iter_rows():
            k=normalizar_objetivo(r[0].value)
            if k: obj=k
            ident=texto(r[2].value)
            if ident not in set(ind['ID Indicador']): continue
            info[ident]={'Objetivo':obj or '', 'Fuente':texto(r[8].value),'Responsable':texto(r[13].value),'Valores originales':{col:texto(r[i].value) for col,i in zip(INDICADORES_COLUMNAS[6:],range(9,13))}}
            for col,i in zip(INDICADORES_COLUMNAS[6:],range(9,13)):
                cell=r[i]
                if isinstance(cell.value,(int,float)) and '%' in cell.number_format:
                    ind.loc[ind['ID Indicador']==ident,col]=f'{cell.value*100:g}%'
    w.close()
    return tareas,ind,avisos,{'objetivos':objetivos,'indicadores':info}

def guardar_excel(db,nombre,archivo,data,tareas,ind,detalle,destino=None):
    if destino is None:
        destino,_=importar_plan(db,nombre,archivo,data,tareas,ind)
    sha=hashlib.sha256(data).hexdigest()
    with conectar(db) as c:
        existentes=c.execute('SELECT id,id_objetivo,num_tarea FROM actividades WHERE plan_id=?',(destino,)).fetchall()
        mapa={(r['id_objetivo'],r['num_tarea']):r['id'] for r in existentes}
        claves={(r.ID_Objetivo,int(r.Num_Tarea)) for r in tareas.itertuples()}
        if len(mapa)!=len(existentes) or claves!=set(mapa) or len(claves)!=len(tareas):
            raise ValueError('Los códigos de actividades no coinciden exactamente. No se modificó el plan existente.')
        previo=c.execute('SELECT id FROM planes WHERE sha256=?',(sha,)).fetchone()
        if previo and previo['id']!=destino: raise ValueError('Este Excel ya está registrado en otro plan.')
        for _,r in tareas.iterrows():
            c.execute('UPDATE actividades SET objetivo=?,actividad=?,responsable=?,plazo=?,mes_estimado=?,presupuesto=? WHERE id=?',(r['Objetivo'],r['Actividad'],r['Académico Responsable'],r['Plazos'],r['Mes Estimado'],float(r['Presupuesto']),mapa[(r['ID_Objetivo'],int(r['Num_Tarea']))]))
        c.execute('DELETE FROM indicadores WHERE plan_id=?',(destino,))
        for _,r in ind.iterrows():
            c.execute('INSERT INTO indicadores(plan_id,id_indicador,indicador,definicion,formula,unidad,frecuencia,base_2024,meta_2025,meta_2026,meta_2027) VALUES (?,?,?,?,?,?,?,?,?,?,?)',(destino,*[texto(r[k]) for k in INDICADORES_COLUMNAS]))
        c.execute('INSERT OR REPLACE INTO detalle_plan VALUES (?,?)',(destino,json.dumps(detalle,ensure_ascii=False)))
        c.execute('INSERT OR IGNORE INTO documentos VALUES (?,?,?,?)',(destino,archivo,sha,data))
    return destino

def detalle_plan(db,pid):
    with conectar(db) as c:
        r=c.execute('SELECT contenido FROM detalle_plan WHERE plan_id=?',(pid,)).fetchone()
    return json.loads(r[0]) if r else {}

def guardar_documento(db,pid,nombre,data):
    with conectar(db) as c: c.execute('INSERT OR IGNORE INTO documentos VALUES (?,?,?,?)',(pid,nombre,hashlib.sha256(data).hexdigest(),data))

def tabla(db,sql,args):
    with conectar(db) as c: return pd.read_sql_query(sql,c,params=args)

def ejecutar(db,sql,args):
    with conectar(db) as c: c.execute(sql,args)
