"""Pruebas de importación: que un archivo parecido al de referencia termine en la valuación correcta."""
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook  # noqa: E402

from helpers import (bytes_de, cliente, libro_con_enunciado, movimientos_guardados, referencia_bytes, reiniciar_base,  # noqa: E402
                     resultados, solo_tabla_bytes, subir)
from excel_export import build_kardex_workbook  # noqa: E402
from importer import _parse_ocr_table_cells, _parse_ocr_table_line, _parse_ocr_table_text, normalize_date  # noqa: E402
from valuation import compare_methods  # noqa: E402

ESPERADO_GRAN_GUSTO = {
    "fifo": (280, 73600.00, 197837.50),
    "lifo": (280, 43558.33, 227879.17),
    "average": (280, 68253.48, 203184.02),
}

OPERACIONES_JUNIO = [
    ("01/06/2026", "Compra", 600, 180),
    ("04/06/2026", "Compra", 750, 195),
    ("09/06/2026", "Venta", 900, 260),
    ("14/06/2026", "Compra", 500, 210),
    ("19/06/2026", "Compra", 350, 220),
    ("26/06/2026", "Venta", 800, 275),
]

OPERACIONES_JULIO = [
    ("01/07/2026", "Inv. Inicial", 400, 150),
    ("03/07/2026", "Compra", 800, 158),
    ("08/07/2026", "Venta", 700, 230),
    ("12/07/2026", "Compra", 600, 165),
    ("16/07/2026", "Venta", 900, 240),
    ("20/07/2026", "Compra", 1000, 172),
    ("25/07/2026", "Venta", 650, 245),
    ("29/07/2026", "Compra", 450, 168),
    ("03/08/2026", "Venta", 800, 250),
    ("07/08/2026", "Compra", 700, 180),
    ("12/08/2026", "Venta", 850, 255),
    ("18/08/2026", "Compra", 500, 185),
    ("24/08/2026", "Venta", 450, 260),
    ("29/08/2026", "Compra", 300, 190),
]


def libro_con_ejercicios():
    workbook = Workbook()
    first = workbook.active
    first.title = "Ejercicio 1 (Junio 2026)"
    second = workbook.create_sheet("Ejercicio 2 (Julio-Ago 2026)")
    for worksheet, operations, headers in (
        (first, OPERACIONES_JUNIO, ["Fecha", "Operación", "Cantidad", "Precio unitario (Q)"]),
        (second, OPERACIONES_JULIO, ["Fecha", "Concepto", "Cantidad", "Valor unidad (Q)"]),
    ):
        worksheet.append(headers)
        for operation in operations:
            worksheet.append(operation)
    return bytes_de(workbook)


class Base(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        self.client = cliente()

    def verificar(self, esperado, res=None):
        res = res or resultados()
        for metodo, (unidades, inventario, costo) in esperado.items():
            resumen = res[metodo]["summary"]
            self.assertAlmostEqual(resumen["final_quantity"], unidades, places=4, msg=metodo)
            self.assertAlmostEqual(resumen["final_value"], inventario, places=2, msg=metodo)
            self.assertAlmostEqual(resumen["cost_of_sales"], costo, places=2, msg=metodo)
            self.assertTrue(res[metodo]["validations"]["equation_balances"], metodo)


class ArchivoDeReferenciaTests(Base):
    def test_excel_completo(self):
        mensaje = subir(self.client, ("VALUACION.xlsx", referencia_bytes()))
        self.assertIn("10 movimientos importados", mensaje)
        self.verificar(ESPERADO_GRAN_GUSTO)

    def test_movimientos_leidos(self):
        subir(self.client, ("VALUACION.xlsx", referencia_bytes()))
        filas = movimientos_guardados()
        self.assertEqual([f["description"] for f in filas],
                         ["SALDO INVENTARIO", "COMPRA 1", "VENTA 1", "VENTA 2", "COMPRA 2", "VENTA 3", "VENTA 4",
                          "COMPRA 3", "VENTA 5", "VENTA 6"])
        self.assertEqual([f["quantity"] for f in filas], [300, 215, 265, 50, 500, 360, 75, 240, 100, 125])
        self.assertEqual([f["sale_price"] for f in filas if f["type"] == "salida"], [355, 355, 375, 375, 375, 380])
        self.assertEqual(filas[0]["date"], "2023-07-01")
        self.assertEqual(filas[-1]["date"], "2023-07-25")

    def test_solo_la_tabla_sin_enunciado(self):
        """Regresión: el saldo inicial quedaba con la fecha de hoy, se ordenaba al final y las ventas fallaban."""
        mensaje = subir(self.client, ("tabla.xlsx", solo_tabla_bytes()))
        self.assertNotIn("No se pudo", mensaje)
        filas = movimientos_guardados()
        self.assertEqual(filas[0]["description"], "SALDO INVENTARIO")
        self.assertEqual(filas[0]["date"], "2023-07-01")
        self.verificar(ESPERADO_GRAN_GUSTO)

    def test_las_ventas_partidas_por_capa_quedan_como_una_sola(self):
        subir(self.client, ("tabla.xlsx", solo_tabla_bytes()))
        ventas = [f for f in movimientos_guardados() if f["type"] == "salida"]
        self.assertEqual([f["quantity"] for f in ventas], [265, 50, 360, 75, 100, 125])

    def test_dos_archivos_iguales_en_la_misma_carga_no_duplican(self):
        mensaje = subir(self.client, ("a.xlsx", referencia_bytes()), ("b.xlsx", referencia_bytes()))
        self.assertEqual(len(movimientos_guardados()), 10)
        self.assertIn("repetidas", mensaje)
        self.verificar(ESPERADO_GRAN_GUSTO)


class FormatoKardexPorEjercicioTests(Base):
    def test_excel_con_operaciones_importa_ventas_y_precios(self):
        mensaje = subir(self.client, ("ejercicio.xlsx", libro_con_ejercicios()), hoja="Ejercicio 1 (Junio 2026)")
        self.assertIn("6 movimientos importados", mensaje)
        movimientos = movimientos_guardados()
        self.assertEqual([row["type"] for row in movimientos], ["entrada", "entrada", "salida", "entrada", "entrada", "salida"])
        self.assertEqual([row["date"] for row in movimientos], [
            "2026-06-01", "2026-06-04", "2026-06-09", "2026-06-14", "2026-06-19", "2026-06-26",
        ])
        self.assertEqual([row["sale_price"] for row in movimientos if row["type"] == "salida"], [260, 275])
        self.assertEqual([row["description"] for row in movimientos], [
            "COMPRA 1", "COMPRA 2", "VENTA 1", "COMPRA 3", "COMPRA 4", "VENTA 2",
        ])
        calculated = {result["method"]: result for result in compare_methods(movimientos)}
        expected = {
            "fifo": (108500, [(150, 210), (350, 220)]),
            "lifo": (91500, [(450, 180), (50, 210)]),
            "average": (102596.15384615384, [(500, 205.19230769230768)]),
        }
        for method, (final_value, layers) in expected.items():
            result = calculated[method]
            self.assertAlmostEqual(result["summary"]["final_quantity"], 500)
            self.assertAlmostEqual(result["summary"]["final_value"], final_value, places=2)
            self.assertEqual(
                [(layer["quantity"], layer["unit_cost"]) for layer in result["layers"]],
                layers,
            )
            self.assertTrue(result["validations"]["equation_balances"])
        self.assertAlmostEqual(calculated["fifo"]["summary"]["sales_value"], 454000)

        report = build_kardex_workbook(list(calculated.values()))
        details = [row[1].value for row in report.active.iter_rows() if row[1].value]
        self.assertTrue({"COMPRA 1", "COMPRA 2", "COMPRA 3", "COMPRA 4", "VENTA 1", "VENTA 2"} <= set(details))
        totals = {}
        current_method = None
        for row in report.active.iter_rows():
            if row[0].value in {"PEPS", "UEPS", "PROMEDIO PONDERADO"}:
                current_method = row[0].value
            if current_method and row[8].value == 500 and row[8].font.b and row[10].value is not None:
                totals[current_method] = row[10].value
        self.assertAlmostEqual(totals["PEPS"], 108500, places=2)
        self.assertAlmostEqual(totals["UEPS"], 91500, places=2)
        self.assertAlmostEqual(totals["PROMEDIO PONDERADO"], 102596.15384615384, places=2)

    def test_excel_multihoja_exige_seleccion_y_permite_importar_ambos_ejercicios(self):
        workbook = libro_con_ejercicios()
        preview = self.client.post(
            "/upload/sheets",
            data={"file": (io.BytesIO(workbook), "ejercicios.xlsx")},
            content_type="multipart/form-data",
        )
        self.assertEqual(preview.status_code, 200)
        self.assertEqual(
            [(sheet["name"], sheet["movements"]) for sheet in preview.get_json()["sheets"]],
            [("Ejercicio 1 (Junio 2026)", 6), ("Ejercicio 2 (Julio-Ago 2026)", 14)],
        )

        mensaje = subir(self.client, ("ejercicios.xlsx", workbook))
        self.assertIn("Selecciona una sola hoja", mensaje)
        self.assertEqual(movimientos_guardados(), [])

        mensaje = subir(self.client, ("ejercicios.xlsx", workbook), hoja="Ejercicio 1 (Junio 2026)")
        self.assertIn("6 movimientos importados", mensaje)
        self.assertEqual(len(movimientos_guardados()), 6)

        self.client.post("/reset-evaluations")
        mensaje = subir(self.client, ("ejercicios.xlsx", workbook), hoja="Ejercicio 2 (Julio-Ago 2026)")
        self.assertIn("14 movimientos importados", mensaje)
        movements = movimientos_guardados()
        self.assertEqual(len(movements), 14)
        self.assertEqual(movements[0]["description"], "SALDO INVENTARIO")
        self.assertEqual(movements[1]["description"], "COMPRA 1")
        self.assertEqual(movements[-1]["date"], "2026-08-29")
        for result in resultados().values():
            self.assertAlmostEqual(result["summary"]["final_quantity"], 400)
            self.assertTrue(result["validations"]["equation_balances"])


class ImagenesOcrTests(unittest.TestCase):
    def test_parsea_columnas_aisladas_con_fecha_y_cantidad_corregidas(self):
        counters = {"entrada": 0, "salida": 0}
        row = _parse_ocr_table_cells(
            ["06/1 0/2026", "VENTA", "50", "215.00", "204,250.00"],
            counters,
            "imagen!11",
        )

        self.assertEqual(row["date"], "2026-10-06")
        self.assertEqual(row["movement_type"], "salida")
        self.assertEqual(row["quantity"], 950)
        self.assertEqual(row["sale_price"], 215)

    def test_recupera_cantidad_ilegible_usando_precio_y_total(self):
        counters = {"entrada": 0, "salida": 0}
        row = _parse_ocr_table_cells(
            ["25/09/2026", "COMPRA", "", "150.00", "90,000.00"],
            counters,
            "imagen!8",
        )

        self.assertEqual(row["quantity"], 600)
        self.assertEqual(row["unit_cost"], 150)

    def test_lee_todas_las_filas_de_una_tabla_cuando_no_hay_separadores(self):
        text = "\n".join(
            f"{date} | {operation} | {quantity} | Q {price:.2f}"
            for date, operation, quantity, price in OPERACIONES_JUNIO
        )

        rows = _parse_ocr_table_text(text)

        self.assertEqual(len(rows), len(OPERACIONES_JUNIO))
        self.assertEqual([row["quantity"] for row in rows], [600, 750, 900, 500, 350, 800])
        self.assertEqual([row["date"] for row in rows], [
            "2026-06-01", "2026-06-04", "2026-06-09",
            "2026-06-14", "2026-06-19", "2026-06-26",
        ])
        self.assertEqual([row["unit_cost"] or row["sale_price"] for row in rows], [
            180, 195, 260, 210, 220, 275,
        ])

    def test_lee_fila_de_compra_con_total_y_corrige_precio_unitario(self):
        counters = {"entrada": 0, "salida": 0}
        row = _parse_ocr_table_line(
            "03/07/2026 | COMPRA | 800 | Q 158.00 | Q 126,400.00",
            counters,
            "imagen!1",
        )
        self.assertEqual(row["date"], "2026-07-03")
        self.assertEqual(row["movement_type"], "entrada")
        self.assertEqual(row["description"], "COMPRA 1")
        self.assertEqual(row["quantity"], 800)
        self.assertEqual(row["unit_cost"], 158)

    def test_lee_fila_de_venta_y_reconoce_saldo_inicial(self):
        counters = {"entrada": 0, "salida": 0}
        sale = _parse_ocr_table_line(
            "08/07/2026 | VENTA | 700 | Q 230.00 | Q 161,000.00",
            counters,
            "imagen!1",
        )
        opening = _parse_ocr_table_line(
            "01/07/2026 | INV. INICIAL | 400 | Q 150.00 | Q 60,000.00",
            counters,
            "imagen!2",
        )
        self.assertEqual((sale["movement_type"], sale["quantity"], sale["sale_price"]), ("salida", 700, 230))
        self.assertEqual((opening["movement_type"], opening["description"], opening["unit_cost"]), ("entrada", "SALDO INVENTARIO", 150))

    def test_ignora_filas_incompletas_y_encabezados(self):
        counters = {"entrada": 0, "salida": 0}
        self.assertIsNone(_parse_ocr_table_line("Fecha Operación Cantidad Precio unitario", counters, "imagen!1"))
        self.assertIsNone(_parse_ocr_table_line("08/07/2026 | VENTA |", counters, "imagen!2"))


LINEAS_BASE = [
    "Se le presentan las siguientes operaciones de la empresa Ejemplo, S. A.",
    "Se tiene un saldo de inventario de 100 unidades, con un costo total de Q 1,000",
    "El 1 de agosto se compraron 50 unidades a un precio unitario de Q 12.5.",
    "El 3 de agosto se vendieron 80 unidades a un precio de Q 20 cada una.",
]
# 100 u a Q10 + 50 u a Q12.50; se venden 80
ESPERADO_BASE = {
    "fifo": (70, 825.00, 800.00),      # quedan 20 a Q10 y 50 a Q12.50
    "lifo": (70, 700.00, 925.00),      # salen 50 a Q12.50 y 30 a Q10
    "average": (70, 758.33, 866.67),   # promedio 1,625 / 150
}


class VariantesDelEnunciadoTests(Base):
    def probar(self, lineas, esperado=ESPERADO_BASE):
        mensaje = subir(self.client, ("enunciado.xlsx", libro_con_enunciado(lineas)))
        self.assertNotIn("No pude", mensaje)
        self.verificar(esperado)

    def test_enunciado_base(self):
        self.probar(LINEAS_BASE)

    def test_precio_con_punto_final_de_oracion(self):
        """Regresión: «Q 222.5.» antes se leía como número inválido."""
        self.probar(LINEAS_BASE)
        self.assertAlmostEqual(movimientos_guardados()[1]["unit_cost"], 12.5)

    def test_verbos_en_singular_y_sin_simbolo_de_quetzal(self):
        self.probar([
            "Se tiene un saldo de inventario de 100 unidades con un costo total de 1000",
            "El 1 de agosto se compró 50 unidades a un precio unitario de 12.5",
            "El 3 de agosto se vendió 80 unidades a un precio de 20",
        ])

    def test_con_anio_explicito_en_el_texto(self):
        self.probar(["Operaciones del año 2024"] + LINEAS_BASE)
        self.assertEqual(movimientos_guardados()[1]["date"], "2024-08-01")

    def test_precio_con_miles_y_decimales(self):
        self.probar([
            "Se tiene un saldo de inventario de 100 unidades, con un costo total de Q 1,000.00",
            "El 1 de agosto se compraron 50 unidades a un precio unitario de Q 12.50",
            "El 3 de agosto se vendieron 80 unidades a un precio de Q 1,250.50 cada una",
        ])
        self.assertAlmostEqual(movimientos_guardados()[2]["sale_price"], 1250.50)

    def test_operaciones_en_varios_meses_se_ordenan_por_fecha(self):
        self.probar([
            "Se tiene un saldo de inventario de 100 unidades, con un costo total de Q 1,000",
            "El 3 de septiembre se vendieron 80 unidades a un precio de Q 20 cada una.",
            "El 1 de agosto se compraron 50 unidades a un precio unitario de Q 12.5.",
        ])

    def test_oracion_no_reconocida_no_se_ignora_en_silencio(self):
        """Antes una operación mal redactada se perdía y la valuación salía mal sin avisar."""
        mensaje = subir(self.client, ("enunciado.xlsx", libro_con_enunciado([
            "Se tiene un saldo de inventario de 100 unidades, con un costo total de Q 1,000",
            "El 1 de agosto se compraron 50 unidades a un precio unitario de Q 12.5.",
            "El 3 de agosto la empresa despachó 80 unidades a clientes a Q 20 cada una.",
        ])))
        self.assertIn("No pude interpretar 1 operación", mensaje)
        self.assertEqual(movimientos_guardados(), [])


class CargasSucesivasTests(Base):
    def test_segunda_carga_sin_reiniciar_avisa_que_se_combina(self):
        subir(self.client, ("a.xlsx", referencia_bytes()))
        mensaje = subir(self.client, ("b.xlsx", referencia_bytes()))
        self.assertIn("ya había 10 movimientos guardados", mensaje)

    def test_reiniciar_y_cargar_de_nuevo_da_el_resultado_correcto(self):
        subir(self.client, ("a.xlsx", referencia_bytes()))
        self.client.post("/reset-evaluations")
        mensaje = subir(self.client, ("b.xlsx", referencia_bytes()))
        self.assertNotIn("ya había", mensaje)
        self.verificar(ESPERADO_GRAN_GUSTO)


class CsvTests(Base):
    def csv(self, texto):
        return ("movimientos.csv", texto.encode("utf-8"))

    def test_fechas_dd_mm_aaaa_se_ordenan_cronologicamente(self):
        """Regresión: como texto, «01/08/2023» quedaba antes que «10/07/2023» y la venta fallaba."""
        subir(self.client, self.csv(
            "fecha,tipo,detalle,cantidad,costo unitario\n"
            "05/08/2023,venta,VENTA 1,30,0\n"
            "10/07/2023,compra,COMPRA 1,100,10\n"
            "01/08/2023,compra,COMPRA 2,50,20\n"
        ))
        self.assertEqual([f["date"] for f in movimientos_guardados()], ["2023-07-10", "2023-08-01", "2023-08-05"])
        self.verificar({"fifo": (120, 1700.00, 300.00), "lifo": (120, 1400.00, 600.00)})

    def test_venta_mayor_a_existencias_se_rechaza_con_mensaje_claro(self):
        """Antes se guardaban datos incoherentes y la valuación fallaba con error 500."""
        mensaje = subir(self.client, self.csv("fecha,tipo,detalle,cantidad,costo unitario\n"
                                              "2023-07-10,compra,COMPRA 1,10,5\n2023-07-11,venta,VENTA 1,50,0\n"))
        self.assertIn("No se importó nada", mensaje)
        self.assertIn("VENTA 1", mensaje)
        self.assertIn("excede las unidades disponibles (10)", mensaje)
        self.assertEqual(movimientos_guardados(), [])

    def test_las_pantallas_no_se_caen_si_la_base_ya_tenia_datos_incoherentes(self):
        """Bases antiguas pueden traer ventas mayores a las existencias: las pantallas deben mostrar el error, no un 500."""
        import db as basedatos
        conexion = basedatos.get_db()
        for descripcion, tipo, cantidad in (("COMPRA 1", "entrada", 10), ("VENTA 1", "salida", 50)):
            basedatos.insert_movement(conexion, {"sku": "X", "description": descripcion, "date": "2023-07-10", "type": tipo,
                                                 "quantity": cantidad, "unit_cost": 5, "source": "prueba"})
        conexion.commit()
        conexion.close()
        for ruta in ("/dashboard", "/valuation/fifo", "/valuation/lifo", "/valuation/average", "/valuation/comparison"):
            respuesta = self.client.get(ruta)
            self.assertEqual(respuesta.status_code, 200, ruta)
            self.assertIn("excede las unidades disponibles", respuesta.get_data(as_text=True), ruta)


class NormalizarFechaTests(unittest.TestCase):
    def test_formatos(self):
        n = normalize_date
        self.assertEqual(n("2023-07-05"), "2023-07-05")
        self.assertEqual(n("05/07/2023"), "2023-07-05")
        self.assertEqual(n("5-7-2023"), "2023-07-05")
        self.assertEqual(n("texto raro"), "texto raro")
        self.assertEqual(n(""), "")
        self.assertEqual(n(None), "")

    def test_datetime_de_excel(self):
        from datetime import datetime
        self.assertEqual(normalize_date(datetime(2023, 7, 5)), "2023-07-05")


if __name__ == "__main__":
    unittest.main()
