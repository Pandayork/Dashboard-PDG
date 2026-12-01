"""Reglas de negocio, extracción documental, SQLite y reporte PDF.

Proyecto local de seguimiento de planes de gestión académica UTA.
No ejecuta Streamlit al importarse, facilitando pruebas.
"""
from __future__ import annotations

from datetime import datetime
from contextlib import contextmanager
from html import escape
from io import BytesIO
from pathlib import Path
import hashlib
import re
import sqlite3
import unicodedata
from urllib.parse import urlparse

import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
)

ESTADOS = ("Pendiente", "En proceso", "Completado")
TAREAS_COLUMNAS = [
    "ID_Objetivo", "Num_Tarea", "Objetivo", "Actividad", "Académico Responsable",
    "Plazos", "Mes Estimado", "Presupuesto", "Estado", "Enlace de Evidencia"
]
INDICADORES_COLUMNAS = [
    "ID Indicador", "Indicador", "Definición", "Fórmula", "Unidad", "Frecuencia",
    "Base 2024", "Meta 2025", "Meta 2026", "Meta 2027"
]
DOCENTES_CONOCIDOS = [
    "Sandra Helena Godoy", "Joaquín Rojas Faundes", "Angello Adasme Osandón",
    "Carolina Valencia Jorquera", "Emilio Ulloa Valenzuela", "Dayneri Leon Valladares",
    "David Henriquez Villarroel"
]
ALIAS_DOCENTES = {
    "angello adasme": "Angello Adasme Osandón",
    "carolina valencia": "Carolina Valencia Jorquera",
}


def texto(valor) -> str:
    """Formatea sin convertir nulos de Pandas en la cadena 'nan'."""
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except (ValueError, TypeError):
        pass
    return re.sub(r"\s+", " ", str(valor)).strip()


def sin_acentos(value: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", value.lower())
                   if not unicodedata.combining(c))


def calcular_semaforo(pct: float):
    """Aplica las reglas originales: <40, 40-<70, >=70%."""
    if pct < 40:
        return "CRÍTICO", "🔴", "#C0392B", "Bajo cumplimiento de tareas."
    if pct < 70:
        return "EN ADVERTENCIA", "🟡", "#D68910", "Avance moderado en desarrollo."
    return "ÓPTIMO", "🟢", "#27AE60", "Cumplimiento de actividades de al menos 70%."


def validar_nombre_docente(value: str) -> str:
    """Reconoce nombres conocidos; no inventa responsables desde líneas genéricas."""
    normalized = sin_acentos(texto(value))
    if not normalized:
        return "Por asignar"
    for name in DOCENTES_CONOCIDOS:
        if sin_acentos(name) in normalized:
            return name
    for alias, canonico in ALIAS_DOCENTES.items():
        if alias in normalized:
            return canonico
    # Permitir responsables nuevos solo cuando el campo es explícito (Excel).
    return "Por asignar"


def normalizar_objetivo(valor) -> str | None:
    t = texto(valor)
    if not t:
        return None
    match = re.fullmatch(r"(?:OBJ\s*[-–]?\s*)?(\d{1,3})(?:\.0+)?", t, re.I)
    if not match:
        return None
    num = int(match.group(1))
    return f"OBJ-{num}" if num > 0 else None


def _numero_tarea(actividad: str, fallback: int):
    match = re.match(r"^\s*(\d{1,3})\s*[.)-]\s*(.*)$", actividad, flags=re.S)
    if match:
        return int(match.group(1)), texto(match.group(2))
    return fallback, actividad


def _presupuesto(valor):
    if isinstance(valor, (int, float)):
        return float(valor)
    t = texto(valor).replace("$", "").replace(" ", "")
    if not t:
        return 0.0
    # Formatos chilenos comunes: 1.250.000 y 1.250,50.
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") >= 1 and len(t.rsplit(".", 1)[-1]) == 3:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return 0.0


def parse_excel_plan(file_bytes: bytes):
    """Lee las columnas posicionales del libro descrito por el usuario.

    Conserva valores de celdas combinadas mediante propagación contextual;
    un nuevo objetivo reinicia responsable/título para no arrastrar datos incorrectos.
    """
    wb = load_workbook(BytesIO(file_bytes), read_only=False, data_only=True)
    mensajes = []
    tareas = []
    indicadores = []
    if "OBJCRIACTPLA" not in wb.sheetnames:
        raise ValueError("Falta la hoja obligatoria 'OBJCRIACTPLA'.")
    ws = wb["OBJCRIACTPLA"]
    actual_obj = None
    actual_titulo = ""
    actual_responsable = ""
    contador = {}
    omitidas = 0
    for fila in ws.iter_rows(values_only=True):
        vals = list(fila) + [None] * max(0, 10 - len(fila))
        detected_obj = normalizar_objetivo(vals[0])
        if detected_obj:
            if detected_obj != actual_obj:
                actual_obj = detected_obj
                actual_titulo = ""
                actual_responsable = ""
            contador.setdefault(actual_obj, 0)
        titulo = texto(vals[1])
        if titulo and sin_acentos(titulo) not in ("objetivo", "objetivos"):
            actual_titulo = titulo
        responsable = texto(vals[5])
        if responsable and sin_acentos(responsable) not in ("responsable", "academico responsable"):
            actual_responsable = responsable
        actividad = texto(vals[6])
        if not actividad or sin_acentos(actividad) in ("actividad", "actividades"):
            continue
        if not actual_obj:
            omitidas += 1
            continue
        num, descripcion = _numero_tarea(actividad, contador[actual_obj] + 1)
        if not descripcion:
            omitidas += 1
            continue
        contador[actual_obj] = max(contador[actual_obj], num)
        tareas.append({
            "ID_Objetivo": actual_obj,
            "Num_Tarea": num,
            "Objetivo": actual_titulo or "Objetivo sin título (revisar)",
            "Actividad": descripcion,
            "Académico Responsable": actual_responsable or "Por asignar",
            "Plazos": texto(vals[7]),
            "Mes Estimado": texto(vals[8]),
            "Presupuesto": _presupuesto(vals[9]),
            "Estado": "Pendiente",
            "Enlace de Evidencia": "",
        })
    if omitidas:
        mensajes.append(f"Se omitieron {omitidas} filas sin objetivo válido o sin actividad.")
    if "OBJINDMET" in wb.sheetnames:
        ws_ind = wb["OBJINDMET"]
        for fila in ws_ind.iter_rows(values_only=True):
            v = list(fila) + [None] * max(0, 13 - len(fila))
            id_ind = texto(v[2]); nombre = texto(v[3])
            if not id_ind or not nombre:
                continue
            if sin_acentos(id_ind) in ("id indicador", "id_indicador", "n°", "n"):
                continue
            if sin_acentos(nombre) in ("indicador", "indicadores"):
                continue
            indices = [2, 3, 4, 5, 6, 7, 9, 10, 11, 12]
            indicadores.append(dict(zip(INDICADORES_COLUMNAS, [texto(v[i]) for i in indices])))
    else:
        mensajes.append("No se encontró 'OBJINDMET': el diccionario de indicadores estará vacío.")
    wb.close()
    return _finalizar_tareas(tareas), pd.DataFrame(indicadores, columns=INDICADORES_COLUMNAS), mensajes


def _lineas_pdf(page):
    try:
        return page.extract_text_lines(layout=False, strip=True)
    except (AttributeError, TypeError):
        # Recuperación para versiones antiguas de pdfplumber: áreas verticales aproximadas.
        lines = (page.extract_text() or "").splitlines()
        return [{"text": t, "x0": 0, "top": i * page.height / max(1, len(lines))}
                for i, t in enumerate(lines)]


def _encontrar_responsable(texto_izq):
    for linea in texto_izq.splitlines():
        conocido = validar_nombre_docente(linea)
        if conocido != "Por asignar":
            return conocido
    # No asumir que la primera línea de la columna es una persona.
    m = re.search(r"(?i)(?:acad[eé]mico\s+)?responsable\s*[:\-]\s*([^\n]+)", texto_izq)
    if m:
        t = texto(m.group(1))
        if (2 <= len(t.split()) <= 6 and not re.search(r"\b(OBJ|GESTI[ÓO]N|CRONOGRAMA)\b", t, re.I)):
            return t
    return "Por asignar"


def _extraer_actividades(texto_der):
    # Se prefiere el segmento posterior a la frase identificadora.
    start = re.search(r"para\s+lograr\s+esto\s*,?\s*vamos\s+a\s*:", texto_der, re.I)
    contenido = texto_der[start.end():] if start else texto_der
    fin = re.search(r"(?im)^\s*(?:tabla\s+de\s+)?(?:indicadores?|presupuesto|cronograma|nivel\s+base|metas?\s+20\d\d)\b", contenido)
    if fin:
        contenido = contenido[:fin.start()]
    matches = list(re.finditer(r"(?m)^\s*(\d{1,3})\s*[.)]\s+(?=\S)", contenido))
    resultado = []
    for i, m in enumerate(matches):
        siguiente = matches[i + 1].start() if i + 1 < len(matches) else len(contenido)
        desc = texto(contenido[m.end():siguiente])
        desc = re.split(r"(?i)\bacad[eé]mico\s+responsable\b", desc)[0].strip(" .")
        if len(desc) >= 8:
            resultado.append((int(m.group(1)), desc))
    return resultado


def parse_pdf_coordenadas(file_bytes: bytes):
    """Extracción heurística para un PDF nativo de dos columnas y bloques OBJ-N.

    Requiere revisión humana: tablas, saltos de página y PDF escaneados pueden variar.
    """
    tareas = []; mensajes = []; paginas_sin_texto = 0; bloques = 0
    with pdfplumber.open(BytesIO(file_bytes)) as pdf:
        for n_pagina, page in enumerate(pdf.pages, start=1):
            if not (page.extract_text() or "").strip():
                paginas_sin_texto += 1
                continue
            hits = []
            for ln in _lineas_pdf(page):
                match = re.search(r"\bOBJ\s*[-–]\s*(\d{1,3})\b", ln.get("text", ""), re.I)
                if match and float(ln.get("x0", 0)) < page.width * 0.52:
                    hits.append((float(ln.get("top", 0)), f"OBJ-{int(match.group(1))}"))
            # Varias menciones de un mismo objetivo pueden ser el encabezado de su tabla.
            hits = sorted({(round(y, 1), obj) for y, obj in hits})
            hits_filtrados = []
            for y, obj in hits:
                if hits_filtrados and hits_filtrados[-1][1] == obj and y - hits_filtrados[-1][0] < 95:
                    continue
                hits_filtrados.append((y, obj))
            for i, (y, obj) in enumerate(hits_filtrados):
                y0 = max(0, y - 5)
                y1 = hits_filtrados[i + 1][0] - 4 if i + 1 < len(hits_filtrados) else page.height
                if y1 <= y0 + 12:
                    continue
                bloques += 1
                izq = page.crop((0, y0, page.width * 0.43, y1)).extract_text() or ""
                der = page.crop((page.width * 0.33, y0, page.width, y1)).extract_text() or ""
                responsable = _encontrar_responsable(izq)
                match_intro = re.search(r"para\s+lograr\s+esto\s*,?\s*vamos\s+a\s*:", der, re.I)
                intro = der[:match_intro.start()] if match_intro else ""
                titulo = texto(intro)
                titulo = re.sub(r"(?i)^\s*OBJ\s*[-–]\s*\d+", "", titulo).strip()
                if not titulo:
                    titulo = "Objetivo sin título (revisar)"
                n_tareas = 0
                for numero, actividad in _extraer_actividades(der):
                    n_tareas += 1
                    tareas.append({
                        "ID_Objetivo": obj, "Num_Tarea": numero, "Objetivo": titulo,
                        "Actividad": actividad, "Académico Responsable": responsable,
                        "Plazos": "", "Mes Estimado": "", "Presupuesto": 0.0,
                        "Estado": "Pendiente", "Enlace de Evidencia": ""
                    })
                if n_tareas == 0:
                    mensajes.append(f"Página {n_pagina}, {obj}: no se extrajeron actividades; revisar el PDF.")
    if paginas_sin_texto:
        mensajes.append(f"{paginas_sin_texto} página(s) sin texto: los PDF escaneados requieren OCR externo.")
    if bloques == 0:
        mensajes.append("No se reconocieron bloques OBJ-N. Verifique la distribución a dos columnas.")
    mensajes.append("PDF: verifique manualmente objetivos, responsables y actividades antes de importar; "
                     "las tablas de indicadores/metas no se extraen todavía de este formato.")
    return _finalizar_tareas(tareas), pd.DataFrame(columns=INDICADORES_COLUMNAS), mensajes


def _finalizar_tareas(tareas):
    df = pd.DataFrame(tareas, columns=TAREAS_COLUMNAS)
    if df.empty:
        return df
    # Solo eliminar duplicación exacta del extractor, sin descartar actividades distintas con misma numeración.
    df = df.drop_duplicates(subset=["ID_Objetivo", "Num_Tarea", "Actividad", "Académico Responsable"])
    df["Num_Tarea"] = df["Num_Tarea"].astype(int)
    df["Presupuesto"] = pd.to_numeric(df["Presupuesto"], errors="coerce").fillna(0.0)
    return df.reset_index(drop=True)


def procesar_archivo(file_bytes: bytes, extension: str):
    if not file_bytes:
        raise ValueError("El archivo está vacío.")
    if len(file_bytes) > 30 * 1024 * 1024:
        raise ValueError("Archivo superior al máximo permitido de 30 MB.")
    ext = extension.lower().lstrip(".")
    if ext == "xlsx":
        return parse_excel_plan(file_bytes)
    if ext == "pdf":
        return parse_pdf_coordenadas(file_bytes)
    raise ValueError("Solo se admiten archivos PDF y XLSX.")


def diagnosticar_tareas(df: pd.DataFrame):
    if df.empty:
        return ["No se extrajeron actividades."]
    advertencias = []
    sin_resp = int(df["Académico Responsable"].eq("Por asignar").sum())
    sin_titulo = int(df["Objetivo"].str.contains("sin título", case=False).sum())
    if sin_resp:
        advertencias.append(f"{sin_resp} actividad(es) sin responsable reconocido.")
    if sin_titulo:
        advertencias.append(f"{sin_titulo} actividad(es) con título de objetivo pendiente de revisión.")
    return advertencias


@contextmanager
def conectar(db_path):
    """Transacción controlada con cierre real de la conexión SQLite."""
    path = Path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(path), timeout=20)
    try:
        con.row_factory = sqlite3.Row
        con.execute("PRAGMA foreign_keys=ON")
        con.execute("PRAGMA busy_timeout=20000")
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


def iniciar_db(db_path):
    with conectar(db_path) as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS planes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            archivo TEXT NOT NULL,
            formato TEXT NOT NULL,
            sha256 TEXT NOT NULL UNIQUE,
            creado_en TEXT NOT NULL DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS actividades (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            plan_id INTEGER NOT NULL REFERENCES planes(id) ON DELETE CASCADE,
            clave_fuente TEXT NOT NULL,
            id_objetivo TEXT NOT NULL,
            num_tarea INTEGER NOT NULL,
            objetivo TEXT NOT NULL,
            actividad TEXT NOT NULL,
            responsable TEXT NOT NULL,
            plazo TEXT,
            mes_estimado TEXT,
            presupuesto REAL NOT NULL DEFAULT 0,
            estado TEXT NOT NULL DEFAULT 'Pendiente' CHECK (estado IN ('Pendiente','En proceso','Completado')),
            evidencia_url TEXT NOT NULL DEFAULT '',
            actualizado_en TEXT,
            UNIQUE(plan_id,clave_fuente)
        );
        CREATE TABLE IF NOT EXISTS indicadores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            plan_id INTEGER NOT NULL REFERENCES planes(id) ON DELETE CASCADE,
            id_indicador TEXT,
            indicador TEXT,
            definicion TEXT,
            formula TEXT,
            unidad TEXT,
            frecuencia TEXT,
            base_2024 TEXT,
            meta_2025 TEXT,
            meta_2026 TEXT,
            meta_2027 TEXT
        );
        CREATE TABLE IF NOT EXISTS historial (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            actividad_id INTEGER NOT NULL REFERENCES actividades(id) ON DELETE CASCADE,
            estado_anterior TEXT NOT NULL,
            estado_nuevo TEXT NOT NULL,
            evidencia_anterior TEXT NOT NULL,
            evidencia_nueva TEXT NOT NULL,
            observacion TEXT NOT NULL DEFAULT '',
            fecha_cambio TEXT NOT NULL DEFAULT (datetime('now'))
        );
        """)


def _clave_fuente(row):
    raw = "|".join([
        texto(row["ID_Objetivo"]), texto(row["Num_Tarea"]),
        texto(row["Actividad"]).lower(), texto(row["Académico Responsable"]).lower()
    ])
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def importar_plan(db_path, nombre, archivo, file_bytes, tareas, indicadores):
    if tareas.empty:
        raise ValueError("No hay actividades para importar; revise el documento original.")
    if not texto(nombre):
        raise ValueError("Ingrese un nombre para el plan.")
    sha = hashlib.sha256(file_bytes).hexdigest()
    with conectar(db_path) as con:
        previo = con.execute("SELECT id FROM planes WHERE sha256=?", (sha,)).fetchone()
        if previo:
            return int(previo["id"]), False
        cur = con.execute("INSERT INTO planes(nombre,archivo,formato,sha256) VALUES (?,?,?,?)",
                          (texto(nombre), texto(archivo), Path(archivo).suffix.lower(), sha))
        plan_id = int(cur.lastrowid)
        for _, row in tareas.iterrows():
            con.execute("""
                INSERT OR IGNORE INTO actividades (
                    plan_id, clave_fuente, id_objetivo, num_tarea, objetivo,
                    actividad, responsable, plazo, mes_estimado, presupuesto, estado, evidencia_url
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (plan_id, _clave_fuente(row), texto(row["ID_Objetivo"]),
                  int(row["Num_Tarea"]), texto(row["Objetivo"]), texto(row["Actividad"]),
                  texto(row["Académico Responsable"]), texto(row["Plazos"]),
                  texto(row["Mes Estimado"]), float(row["Presupuesto"]), "Pendiente", ""))
        for _, row in indicadores.iterrows():
            con.execute("""INSERT INTO indicadores(
                 plan_id,id_indicador,indicador,definicion,formula,unidad,frecuencia,
                 base_2024,meta_2025,meta_2026,meta_2027
                 ) VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (plan_id, *[texto(row[c]) for c in INDICADORES_COLUMNAS]))
    return plan_id, True


def listar_planes(db_path):
    with conectar(db_path) as con:
        return pd.read_sql_query("SELECT * FROM planes ORDER BY id DESC", con)


def cargar_tareas(db_path, plan_id):
    with conectar(db_path) as con:
        df = pd.read_sql_query("""SELECT id, plan_id, id_objetivo AS 'ID_Objetivo',
            num_tarea AS 'Num_Tarea', objetivo AS 'Objetivo', actividad AS 'Actividad',
            responsable AS 'Académico Responsable', plazo AS 'Plazos',
            mes_estimado AS 'Mes Estimado', presupuesto AS 'Presupuesto',
            estado AS 'Estado', evidencia_url AS 'Enlace de Evidencia',
            actualizado_en AS 'Actualizado'
            FROM actividades WHERE plan_id=?""", con, params=(int(plan_id),))
    if not df.empty:
        df["Orden objetivo"] = pd.to_numeric(df["ID_Objetivo"].str.extract(r"(\d+)")[0], errors="coerce")
        df.sort_values(["Orden objetivo", "Num_Tarea", "id"], inplace=True, kind="stable")
        df.drop(columns=["Orden objetivo"], inplace=True)
        df.reset_index(drop=True, inplace=True)
    return df


def cargar_indicadores(db_path, plan_id):
    with conectar(db_path) as con:
        return pd.read_sql_query("""SELECT id_indicador AS 'ID Indicador', indicador AS 'Indicador',
            definicion AS 'Definición', formula AS 'Fórmula', unidad AS 'Unidad',
            frecuencia AS 'Frecuencia', base_2024 AS 'Base 2024', meta_2025 AS 'Meta 2025',
            meta_2026 AS 'Meta 2026', meta_2027 AS 'Meta 2027'
            FROM indicadores WHERE plan_id=? ORDER BY id""", con, params=(int(plan_id),))


def cargar_historial(db_path, plan_id, limite=300):
    with conectar(db_path) as con:
        return pd.read_sql_query("""SELECT h.fecha_cambio AS Fecha, a.id_objetivo AS Objetivo,
             a.num_tarea AS Tarea, h.estado_anterior AS 'Estado anterior',
             h.estado_nuevo AS 'Estado nuevo', h.evidencia_nueva AS Evidencia,
             h.observacion AS Observación
             FROM historial h JOIN actividades a ON a.id=h.actividad_id
             WHERE a.plan_id=? ORDER BY h.id DESC LIMIT ?""",
            con, params=(int(plan_id), int(limite)))


def validar_enlace(url: str):
    url = texto(url)
    if not url:
        return ""
    if len(url) > 2048:
        raise ValueError("El enlace de evidencia supera 2048 caracteres.")
    parsed = urlparse(url)
    host = (parsed.hostname or "").lower()
    if parsed.scheme != "https" or not host:
        raise ValueError("La evidencia debe ser una URL HTTPS.")
    permitidos = ("drive.google.com", "docs.google.com", "onedrive.live.com", "1drv.ms")
    if host not in permitidos and not host.endswith(".sharepoint.com"):
        raise ValueError("Se permiten enlaces de Google Drive, Google Docs, OneDrive o SharePoint.")
    return url


def actualizar_actividad(db_path, actividad_id, plan_id, estado, evidencia, observacion=""):
    if estado not in ESTADOS:
        raise ValueError("Estado de actividad inválido.")
    evidencia = validar_enlace(evidencia)
    with conectar(db_path) as con:
        row = con.execute("SELECT * FROM actividades WHERE id=? AND plan_id=?",
                          (int(actividad_id), int(plan_id))).fetchone()
        if row is None:
            raise ValueError("La actividad no pertenece al plan seleccionado.")
        if row["estado"] == estado and row["evidencia_url"] == evidencia:
            return False
        con.execute("""UPDATE actividades SET estado=?, evidencia_url=?,
                      actualizado_en=datetime('now') WHERE id=?""",
                    (estado, evidencia, int(actividad_id)))
        con.execute("""INSERT INTO historial(actividad_id,estado_anterior,estado_nuevo,
                     evidencia_anterior,evidencia_nueva,observacion)
                     VALUES(?,?,?,?,?,?)""",
                    (int(actividad_id), row["estado"], estado, row["evidencia_url"],
                     evidencia, texto(observacion)[:2000]))
    return True


def resumen_global(df: pd.DataFrame):
    total = len(df)
    counts = df["Estado"].value_counts() if total else pd.Series(dtype=int)
    pendientes = int(counts.get("Pendiente", 0))
    proceso = int(counts.get("En proceso", 0))
    completas = int(counts.get("Completado", 0))
    pct = (100.0 * completas / total) if total else 0.0
    sin_evidencia = int(((df["Estado"] == "Completado") &
        (df["Enlace de Evidencia"].fillna("").astype(str).str.strip() == "")).sum()) if total else 0
    return {"total": total, "pendientes": pendientes, "proceso": proceso,
            "completadas": completas, "porcentaje": pct, "completadas_sin_evidencia": sin_evidencia}


def resumen_por_objetivo(df: pd.DataFrame):
    if df.empty:
        return pd.DataFrame(columns=["Objetivo", "Total", "Pendiente", "En proceso", "Completado", "Cumplimiento (%)", "Semáforo"])
    rows = []
    for id_obj, group in df.groupby("ID_Objetivo", sort=False):
        r = resumen_global(group)
        sem, emoji, _, _ = calcular_semaforo(r["porcentaje"])
        rows.append({"Objetivo": id_obj, "Total": r["total"],
                     "Pendiente": r["pendientes"], "En proceso": r["proceso"],
                     "Completado": r["completadas"],
                     "Cumplimiento (%)": round(r["porcentaje"], 1),
                     "Semáforo": f"{emoji} {sem}"})
    out = pd.DataFrame(rows)
    out["n"] = pd.to_numeric(out["Objetivo"].str.extract(r"(\d+)")[0], errors="coerce")
    return out.sort_values("n").drop(columns="n").reset_index(drop=True)


def resumen_por_responsable(df: pd.DataFrame):
    if df.empty:
        return pd.DataFrame(columns=["Responsable", "Total", "Completadas", "Cumplimiento (%)"])
    rows = []
    for resp, group in df.groupby("Académico Responsable", sort=True):
        r = resumen_global(group)
        rows.append({"Responsable": resp, "Total": r["total"],
                     "Completadas": r["completadas"], "Cumplimiento (%)": round(r["porcentaje"], 1)})
    return pd.DataFrame(rows)


def _fuente_pdf():
    candidates = [
        ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ]
    for regular, negrita in candidates:
        if Path(regular).is_file() and Path(negrita).is_file():
            if "UTARegular" not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont("UTARegular", regular))
                pdfmetrics.registerFont(TTFont("UTABold", negrita))
            return "UTARegular", "UTABold"
    return "Helvetica", "Helvetica-Bold"


def generar_pdf_reporte(nombre_plan, df, indicadores=None):
    """Informe consolidado exportable con tablas paginadas y enlaces como texto."""
    if df.empty:
        raise ValueError("No existen actividades para el informe.")
    normal, negrita = _fuente_pdf()
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), leftMargin=36,
                            rightMargin=36, topMargin=42, bottomMargin=43)
    styles = getSampleStyleSheet()
    titulo = ParagraphStyle("TituloUTA", parent=styles["Heading1"], fontName=negrita,
                           fontSize=17, leading=21, textColor=colors.HexColor("#19335A"), spaceAfter=12)
    sub = ParagraphStyle("SubUTA", parent=styles["Heading2"], fontName=negrita,
                        fontSize=11, leading=14, textColor=colors.HexColor("#19335A"), spaceBefore=10, spaceAfter=7)
    par = ParagraphStyle("ParUTA", parent=styles["BodyText"], fontName=normal,
                        fontSize=8, leading=11)
    small = ParagraphStyle("SmallUTA", parent=par, fontSize=6.7, leading=8.8)
    smallbold = ParagraphStyle("SmallBoldUTA", parent=small, fontName=negrita, textColor=colors.white)
    data = resumen_global(df)
    sem, _, _, _ = calcular_semaforo(data["porcentaje"])
    resumen = resumen_por_objetivo(df)
    story = [Paragraph("UNIVERSIDAD DE TARAPACÁ", titulo),
             Paragraph("Informe de seguimiento de Plan de Gestión Académica (2025-2027)", sub),
             Paragraph(f"<b>Plan:</b> {escape(str(nombre_plan))}", par),
             Paragraph(f"<b>Generado:</b> {datetime.now().strftime('%d-%m-%Y %H:%M')} | "
                       f"<b>Actividades:</b> {data['total']} | "
                       f"<b>Completadas:</b> {data['completadas']} | "
                       f"<b>En proceso:</b> {data['proceso']} | "
                       f"<b>Pendientes:</b> {data['pendientes']}", par),
             Paragraph(f"<b>Cumplimiento:</b> {data['porcentaje']:.1f}% | "
                       f"<b>Semáforo:</b> {sem}", par),
             Spacer(1, 8),
             Paragraph("Criterio: cumplimiento = actividades Completadas / total de actividades x 100. "
                       "Las actividades En proceso no aportan porcentaje parcial.", par),
             Spacer(1, 6),
             HRFlowable(width="100%", thickness=1, color=colors.HexColor("#19335A")),
             Paragraph("Resumen por objetivo", sub)]

    def P(v, style=small):
        return Paragraph(escape(texto(v)).replace("\n", "<br/>"), style)

    header = ["Objetivo", "Total", "Pendiente", "En proceso", "Completado", "Cumplimiento", "Semáforo"]
    matrix = [[P(x, smallbold) for x in header]]
    for _, row in resumen.iterrows():
        matrix.append([P(row["Objetivo"]), P(row["Total"]), P(row["Pendiente"]),
                       P(row["En proceso"]), P(row["Completado"]),
                       P(f"{row['Cumplimiento (%)']:.1f}%"),
                       P(row["Semáforo"].split(" ", 1)[-1])])
    t = Table(matrix, colWidths=[89, 65, 80, 80, 75, 110, 115], repeatRows=1, hAlign="LEFT")
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#19335A")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F5F9")]),
        ("GRID", (0, 0), (-1, -1), .3, colors.HexColor("#CDD5DF")),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
    ]))
    story += [t, Spacer(1, 10)]
    if data["completadas_sin_evidencia"]:
        story.append(Paragraph(f"<b>Observación:</b> {data['completadas_sin_evidencia']} "
                               "actividad(es) completada(s) sin enlace de evidencia.", par))
    story.append(Paragraph("Detalle de actividades", sub))
    task_header = ["Objetivo / N°", "Actividad", "Responsable", "Estado", "Evidencia (URL)"]
    task_rows = [[P(x, smallbold) for x in task_header]]
    for _, row in df.iterrows():
        task_rows.append([
            P(f"{row['ID_Objetivo']} / {row['Num_Tarea']}"),
            P(row["Actividad"]), P(row["Académico Responsable"]),
            P(row["Estado"]), P(row["Enlace de Evidencia"] or "Sin evidencia")
        ])
    tasks_table = Table(task_rows, colWidths=[79, 278, 127, 72, 210],
                        repeatRows=1, hAlign="LEFT")
    tasks_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#19335A")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F5F9")]),
        ("GRID", (0, 0), (-1, -1), .3, colors.HexColor("#CDD5DF")),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story += [tasks_table]
    if indicadores is not None and not indicadores.empty:
        story += [Spacer(1, 10), Paragraph("Diccionario de indicadores y metas", sub),
                  Paragraph("Las metas del plan se muestran como referencia; no equivalen "
                            "automáticamente a resultados ejecutados ni al porcentaje de tareas.", par), Spacer(1, 7)]
        ind_rows = [[P(x, smallbold) for x in ["ID", "Indicador", "Base 2024", "Meta 2025", "Meta 2026", "Meta 2027"]]]
        for _, row in indicadores.iterrows():
            ind_rows.append([P(row["ID Indicador"]), P(row["Indicador"]),
                             P(row["Base 2024"]), P(row["Meta 2025"]),
                             P(row["Meta 2026"]), P(row["Meta 2027"])])
        ti = Table(ind_rows, colWidths=[75, 270, 102, 102, 102, 102], repeatRows=1, hAlign="LEFT")
        ti.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#19335A")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F5F9")]),
            ("GRID", (0, 0), (-1, -1), .3, colors.HexColor("#CDD5DF")),
        ]))
        story.append(ti)

    def encabezado_pie(canvas, documento):
        canvas.saveState()
        w, _ = landscape(A4)
        canvas.setStrokeColor(colors.HexColor("#19335A"))
        canvas.line(36, 31, w - 36, 31)
        canvas.setFont(normal, 7)
        canvas.drawString(36, 18, "Sistema local de seguimiento de planes de gestión - UTA")
        canvas.drawRightString(w - 36, 18, f"Página {documento.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=encabezado_pie, onLaterPages=encabezado_pie)
    return buffer.getvalue()
