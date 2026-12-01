"""Pruebas automatizadas con documentos ficticios (no usan datos de UTA)."""
import io
from pathlib import Path
import sys
import tempfile
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from openpyxl import Workbook
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from gestion_core import (
    actualizar_actividad, calcular_semaforo, cargar_historial, cargar_indicadores,
    cargar_tareas, generar_pdf_reporte, importar_plan, iniciar_db, listar_planes,
    parse_excel_plan, parse_pdf_coordenadas, resumen_global, resumen_por_objetivo,
    validar_enlace
)


def excel_ficticio():
    wb = Workbook()
    ws = wb.active
    ws.title = "OBJCRIACTPLA"
    ws.append(["N°", "Objetivo", None, None, None, "Responsable", "Actividades", "Plazos", "Mes estimado", "Presupuesto"])
    ws.append([None] * 10)
    ws.append([1, "Fortalecer la formación práctica", None, None, None,
               "Sandra Helena Godoy", "1. Actualizar plan de práctica docente", "2026", "Marzo", 250000])
    ws.append([None, None, None, None, None, None,
               "2. Aplicar encuesta de seguimiento", "2026", "Junio", 0])
    ws.merge_cells("A3:A4")
    ws.merge_cells("B3:B4")
    ws.merge_cells("F3:F4")
    ws.append([2, "Mejorar proceso de evaluación", None, None, None,
               "Joaquín Rojas Faundes", "Revisar indicadores de aprendizaje", "2027", "Julio", 0])
    ind = wb.create_sheet("OBJINDMET")
    ind.append([None] * 13)
    ind.append([None] * 13)
    ind.append([None, None, "IND-1", "Tasa de aplicación", "Definición", "A / B", "%", "Anual", None,
                "20%", "40%", "60%", "80%"])
    buff = io.BytesIO(); wb.save(buff); return buff.getvalue()


def pdf_ficticio():
    buff = io.BytesIO(); c = canvas.Canvas(buff, pagesize=A4)
    c.setFont("Helvetica", 10)
    c.drawString(38, 750, "OBJ-1")
    c.drawString(38, 732, "Sandra Helena Godoy")
    c.drawString(240, 750, "Fortalecer la formacion")
    c.drawString(240, 732, "Para lograr esto, vamos a:")
    c.drawString(240, 713, "1. Actualizar los programas de la carrera")
    c.drawString(240, 695, "2. Aplicar seguimiento a estudiantes")
    c.drawString(38, 615, "OBJ-2")
    c.drawString(38, 596, "Joaquin Rojas Faundes")
    c.drawString(240, 615, "Mejorar procesos academicos")
    c.drawString(240, 596, "Para lograr esto, vamos a:")
    c.drawString(240, 577, "1. Generar una matriz de resultados")
    c.save(); return buff.getvalue()


class GestionUTATests(unittest.TestCase):
    def test_reglas_semaforo(self):
        self.assertEqual(calcular_semaforo(0)[0], "CRÍTICO")
        self.assertEqual(calcular_semaforo(39.999)[0], "CRÍTICO")
        self.assertEqual(calcular_semaforo(40)[0], "EN ADVERTENCIA")
        self.assertEqual(calcular_semaforo(69.999)[0], "EN ADVERTENCIA")
        self.assertEqual(calcular_semaforo(70)[0], "ÓPTIMO")

    def test_excel_celdas_combinadas_y_diccionario(self):
        tareas, indicadores, avisos = parse_excel_plan(excel_ficticio())
        self.assertEqual(len(tareas), 3)
        self.assertEqual(tareas.iloc[0]["ID_Objetivo"], "OBJ-1")
        self.assertEqual(tareas.iloc[1]["Académico Responsable"], "Sandra Helena Godoy")
        self.assertEqual(tareas.iloc[2]["ID_Objetivo"], "OBJ-2")
        self.assertEqual(tareas.iloc[2]["Num_Tarea"], 1)
        self.assertEqual(len(indicadores), 1)
        self.assertEqual(indicadores.iloc[0]["Meta 2027"], "80%")

    def test_pdf_dos_columnas(self):
        tareas, indicadores, avisos = parse_pdf_coordenadas(pdf_ficticio())
        self.assertEqual(len(tareas), 3, (tareas.to_string(), avisos))
        self.assertEqual(set(tareas["ID_Objetivo"]), {"OBJ-1", "OBJ-2"})
        self.assertEqual(tareas.iloc[0]["Académico Responsable"], "Sandra Helena Godoy")
        self.assertEqual(tareas.iloc[-1]["Académico Responsable"], "Joaquín Rojas Faundes")
        self.assertTrue(indicadores.empty)

    def test_persistencia_idempotencia_y_reporte(self):
        data = excel_ficticio()
        tareas, indicadores, _ = parse_excel_plan(data)
        with tempfile.TemporaryDirectory() as tmp:
            db = Path(tmp) / "data" / "planes.sqlite3"
            iniciar_db(db)
            plan, nuevo = importar_plan(db, "Pedagogía de prueba", "plan.xlsx", data, tareas, indicadores)
            self.assertTrue(nuevo)
            self.assertEqual(len(listar_planes(db)), 1)
            guardadas = cargar_tareas(db, plan)
            self.assertEqual(len(guardadas), 3)
            id_actividad = int(guardadas.iloc[0]["id"])
            cambio = actualizar_actividad(db, id_actividad, plan, "Completado",
                    "https://drive.google.com/file/d/ejemplo/view", "Finalizado con evidencia")
            self.assertTrue(cambio)
            self.assertFalse(actualizar_actividad(db, id_actividad, plan, "Completado",
                    "https://drive.google.com/file/d/ejemplo/view"))
            plan_2, nuevo_2 = importar_plan(db, "Pedagogía de prueba", "plan.xlsx", data, tareas, indicadores)
            self.assertFalse(nuevo_2)
            self.assertEqual(plan_2, plan)
            recargadas = cargar_tareas(db, plan)
            self.assertEqual(recargadas.iloc[0]["Estado"], "Completado")
            self.assertEqual(len(cargar_historial(db, plan)), 1)
            self.assertEqual(len(cargar_indicadores(db, plan)), 1)
            resumen = resumen_global(recargadas)
            self.assertAlmostEqual(resumen["porcentaje"], 100 / 3)
            self.assertEqual(resumen_por_objetivo(recargadas).iloc[0]["Cumplimiento (%)"], 50.0)
            pdf = generar_pdf_reporte("Pedagogía de prueba", recargadas, cargar_indicadores(db, plan))
            self.assertTrue(pdf.startswith(b"%PDF"))
            self.assertGreater(len(pdf), 4000)

    def test_enlaces_seguros(self):
        self.assertEqual(validar_enlace(""), "")
        for url in ["http://drive.google.com/a", "javascript:alert(1)",
                    "https://drive.google.com.ejemplo.com", "https://example.com"]:
            with self.assertRaises(ValueError, msg=url):
                validar_enlace(url)
        self.assertEqual(validar_enlace("https://universidad.sharepoint.com/doc"),
                         "https://universidad.sharepoint.com/doc")


if __name__ == "__main__":
    unittest.main()
