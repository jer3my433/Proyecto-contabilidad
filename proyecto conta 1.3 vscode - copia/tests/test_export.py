"""Pruebas de las exportaciones a Excel: deben verse y sumar igual que el Excel «VALUACIÓN DE INVENTARIOS»."""
import io
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import load_workbook  # noqa: E402

from helpers import REFERENCIA, bytes_de, cliente, referencia_bytes, reiniciar_base, subir  # noqa: E402
from excel_export import CURRENCY, DECIMAL, INTEGER, build_kardex_workbook  # noqa: E402
from test_valuation import movements  # noqa: E402
from valuation import compare_methods, evaluate_movements  # noqa: E402


def bloques(ws):
    """Fila donde empieza cada bloque: {'PEPS': 3, 'UEPS': 31, ...}."""
    encontrados = {}
    for fila in range(1, ws.max_row + 1):
        valor = ws.cell(fila, 1).value
        if valor in ("PEPS", "UEPS", "PROMEDIO PONDERADO"):
            encontrados[valor] = fila
    return encontrados


def filas_del_bloque(ws, inicio, siguiente):
    return range(inicio, (siguiente or ws.max_row + 1))


def total_del_bloque(ws, inicio, siguiente):
    """Fila de totales: la última con cantidad y valor finales en negrita."""
    for fila in reversed(list(filas_del_bloque(ws, inicio, siguiente))):
        if ws.cell(fila, 9).value is not None and ws.cell(fila, 9).font.b:
            return ws.cell(fila, 9).value, ws.cell(fila, 11).value
    raise AssertionError("no se encontró la fila de totales")


def agrupar_por_detalle(ws, filas, columna_cant, columna_valor):
    """Suma cantidad y valor por detalle (VENTA 1, COMPRA 2...), contando filas de continuación."""
    totales, detalle = {}, None
    for fila in filas:
        if ws.cell(fila, 2).value:
            detalle = str(ws.cell(fila, 2).value).strip()
        valor = ws.cell(fila, columna_valor).value
        cantidad = ws.cell(fila, columna_cant).value
        if detalle and isinstance(valor, (int, float)) and isinstance(cantidad, (int, float)) and cantidad:
            acumulado = totales.setdefault(detalle, [0.0, 0.0])
            acumulado[0] += cantidad
            acumulado[1] += valor
    return totales


class DisenoDelExcelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.libro = build_kardex_workbook(compare_methods(movements()))
        cls.ws = cls.libro.active
        cls.bloques = bloques(cls.ws)

    def test_hoja_y_orden_de_bloques(self):
        self.assertEqual(self.ws.title, "CONTROL INVENTARIO")
        self.assertEqual(list(self.bloques), ["PEPS", "UEPS", "PROMEDIO PONDERADO"])
        self.assertLess(self.bloques["PEPS"], self.bloques["UEPS"])
        self.assertLess(self.bloques["UEPS"], self.bloques["PROMEDIO PONDERADO"])

    def test_subtitulos_como_en_el_excel(self):
        self.assertEqual(self.ws.cell(self.bloques["PEPS"] + 1, 1).value, "PRIMERO ENTRAR, PRIMERO EN SALIR")
        self.assertEqual(self.ws.cell(self.bloques["UEPS"] + 1, 1).value, "ULTIMO EN ENTRAR, PRIMERO EN SALIR")

    def test_bandas_y_encabezados(self):
        fila = self.bloques["PEPS"] + 4  # tras «Materia Prima / Producto en Proceso»
        self.assertEqual([self.ws.cell(fila, c).value for c in (3, 6, 9)], ["Entradas", "Salidas", "Inventario final"])
        self.assertEqual(self.ws.cell(fila - 1, 3).value, "Materia Prima -MP")
        self.assertEqual(self.ws.cell(fila - 1, 6).value, "Producto en Proceso -PP")
        encabezados = [self.ws.cell(fila + 1, c).value for c in range(1, 12)]
        self.assertEqual(encabezados, ["Fecha ", "Detalle", "Cant", "PU", "V total", "Cant", "PU", "V total", "Cant", "PU", "V total"])
        # Colores del tema del Excel original (naranja, verde y azul oscuros), escritos a mano a propósito.
        for columna, color in ((3, "C55A11"), (6, "548235"), (9, "2F5597")):
            self.assertTrue(self.ws.cell(fila, columna).fill.fgColor.rgb.endswith(color))
            self.assertTrue(self.ws.cell(fila + 1, columna).fill.fgColor.rgb.endswith(color))
        merged = {str(r) for r in self.ws.merged_cells.ranges}
        self.assertTrue({f"C{fila}:E{fila}", f"F{fila}:H{fila}", f"I{fila}:K{fila}"} <= merged)

    def test_fuente_arial_12_y_formatos(self):
        fila_datos = self.bloques["PEPS"] + 6
        for columna in range(1, 12):
            fuente = self.ws.cell(fila_datos, columna).font
            self.assertEqual((fuente.name, fuente.sz), ("Arial", 12))
        saldo = self.bloques["PEPS"] + 6
        self.assertEqual(self.ws.cell(saldo, 3).number_format, INTEGER)
        self.assertEqual(self.ws.cell(saldo, 4).number_format, CURRENCY)
        self.assertEqual(self.ws.cell(saldo + 1, 1).number_format, "d-mmm")

    def test_salidas_sombreadas_en_gris(self):
        fila_venta = next(f for f in range(1, 40) if self.ws.cell(f, 2).value == "VENTA 1")
        for columna in (6, 7, 8):
            self.assertTrue(self.ws.cell(fila_venta, columna).fill.fgColor.rgb.endswith("D9D9D9"))

    def test_fechas_son_fechas_reales_de_excel(self):
        fila = next(f for f in range(1, 40) if self.ws.cell(f, 2).value == "COMPRA 1")
        self.assertEqual(self.ws.cell(fila, 1).value.strftime("%Y-%m-%d"), "2023-07-01")

    def test_totales_finales_de_cada_bloque(self):
        orden = list(self.bloques)
        esperado = {"PEPS": (280, 73600.00), "UEPS": (280, 43558.33), "PROMEDIO PONDERADO": (280, 68253.48)}
        for posicion, nombre in enumerate(orden):
            siguiente = self.bloques[orden[posicion + 1]] if posicion + 1 < len(orden) else None
            cantidad, valor = total_del_bloque(self.ws, self.bloques[nombre], siguiente)
            self.assertAlmostEqual(cantidad, esperado[nombre][0])
            self.assertAlmostEqual(valor, esperado[nombre][1], places=2)

    def test_cuadro_de_ventas_cv_y_mc(self):
        etiquetas = {self.ws.cell(f, 13).value: f for f in range(1, 40) if self.ws.cell(f, 13).value in ("Ventas", "CV", "MC")}
        self.assertEqual(set(etiquetas), {"Ventas", "CV", "MC"})
        encabezado = etiquetas["Ventas"] - 7
        self.assertEqual([self.ws.cell(encabezado, c).value for c in (14, 15, 16)], ["PEPS", "UEPS", "PP"])
        for columna, (cv, mc) in zip((14, 15, 16), ((197837.50, 162112.50), (227879.17, 132070.83), (203184.02, 156765.98))):
            self.assertAlmostEqual(self.ws.cell(etiquetas["Ventas"], columna).value, 359950, places=2)
            self.assertAlmostEqual(self.ws.cell(etiquetas["CV"], columna).value, -cv, places=2)
            self.assertAlmostEqual(self.ws.cell(etiquetas["MC"], columna).value, mc, places=2)
        ventas = [(self.ws.cell(f, 12).value, self.ws.cell(f, 13).value, self.ws.cell(f, 14).value) for f in range(encabezado + 1, etiquetas["Ventas"])]
        self.assertEqual(ventas, [(265, 355, 94075), (50, 355, 17750), (360, 375, 135000), (75, 375, 28125),
                                  (100, 375, 37500), (125, 380, 47500)])


class CoincideConElExcelOriginalTests(unittest.TestCase):
    """Compara celda por celda lo esencial contra los valores calculados del Excel de referencia."""

    @classmethod
    def setUpClass(cls):
        cls.original = load_workbook(REFERENCIA, data_only=True)
        cls.mio = build_kardex_workbook(compare_methods(movements())).active

    def bloque_original(self, titulo):
        ws = self.original["CONTROL INVENTARIO"]
        encontrados = bloques(ws)
        orden = sorted(encontrados.items(), key=lambda par: par[1])
        for posicion, (nombre, fila) in enumerate(orden):
            if nombre == titulo:
                siguiente = orden[posicion + 1][1] if posicion + 1 < len(orden) else None
                return ws, fila, siguiente
        raise AssertionError(titulo)

    def bloque_mio(self, titulo):
        encontrados = bloques(self.mio)
        orden = sorted(encontrados.items(), key=lambda par: par[1])
        for posicion, (nombre, fila) in enumerate(orden):
            if nombre == titulo:
                return self.mio, fila, orden[posicion + 1][1] if posicion + 1 < len(orden) else None
        raise AssertionError(titulo)

    def test_costo_de_cada_venta_y_valor_de_cada_compra(self):
        for titulo in ("PEPS", "UEPS", "PROMEDIO PONDERADO"):
            ws_o, ini_o, sig_o = self.bloque_original(titulo)
            ws_m, ini_m, sig_m = self.bloque_mio(titulo)
            ventas_o = agrupar_por_detalle(ws_o, filas_del_bloque(ws_o, ini_o, sig_o), 6, 8)
            ventas_m = agrupar_por_detalle(ws_m, filas_del_bloque(ws_m, ini_m, sig_m), 6, 8)
            compras_o = agrupar_por_detalle(ws_o, filas_del_bloque(ws_o, ini_o, sig_o), 3, 5)
            compras_m = agrupar_por_detalle(ws_m, filas_del_bloque(ws_m, ini_m, sig_m), 3, 5)
            for detalle, (cantidad, valor) in ventas_o.items():
                if not detalle.startswith("VENTA"):
                    continue
                self.assertIn(detalle, ventas_m, f"{titulo} {detalle}")
                self.assertAlmostEqual(ventas_m[detalle][0], cantidad, msg=f"{titulo} {detalle} cantidad")
                self.assertAlmostEqual(ventas_m[detalle][1], valor, places=2, msg=f"{titulo} {detalle} valor")
            for detalle, (cantidad, valor) in compras_o.items():
                self.assertAlmostEqual(compras_m[detalle][0], cantidad, msg=f"{titulo} {detalle}")
                self.assertAlmostEqual(compras_m[detalle][1], valor, places=2, msg=f"{titulo} {detalle}")

    def test_totales_finales_iguales_al_original(self):
        for titulo in ("PEPS", "UEPS", "PROMEDIO PONDERADO"):
            ws_o, ini_o, sig_o = self.bloque_original(titulo)
            cant_o = val_o = None
            for fila in reversed(list(filas_del_bloque(ws_o, ini_o, sig_o))):
                if ws_o.cell(fila, 9).value == 280 and ws_o.cell(fila, 11).value:
                    cant_o, val_o = ws_o.cell(fila, 9).value, ws_o.cell(fila, 11).value
                    break
            ws_m, ini_m, sig_m = self.bloque_mio(titulo)
            cant_m, val_m = total_del_bloque(ws_m, ini_m, sig_m)
            self.assertEqual(cant_m, cant_o, titulo)
            self.assertAlmostEqual(val_m, val_o, places=2, msg=titulo)

    def test_ventas_cv_y_mc_iguales_al_original(self):
        original = self.original["CONTROL INVENTARIO (3)"]
        for etiqueta, signo in (("Ventas", 1), ("CV", 1), ("MC", 1)):
            fila_o = next(f for f in range(1, 40) if original.cell(f, 13).value == etiqueta)
            fila_m = next(f for f in range(1, 40) if self.mio.cell(f, 13).value == etiqueta)
            for columna in (14, 15, 16):
                self.assertAlmostEqual(self.mio.cell(fila_m, columna).value, original.cell(fila_o, columna).value, places=2,
                                       msg=f"{etiqueta} col {columna}")


class VariantesDeExportacionTests(unittest.TestCase):
    def test_un_solo_metodo_exporta_un_bloque(self):
        libro = build_kardex_workbook([evaluate_movements(movements(), "lifo")])
        self.assertEqual(list(bloques(libro.active)), ["UEPS"])

    def test_cantidades_decimales_usan_formato_decimal(self):
        datos = [{"date": "2023-01-01", "type": "entrada", "quantity": 10.5, "unit_cost": 4, "description": "COMPRA 1"}]
        ws = build_kardex_workbook([evaluate_movements(datos, "fifo")]).active
        fila = next(f for f in range(1, 20) if ws.cell(f, 2).value == "COMPRA 1")
        self.assertEqual(ws.cell(fila, 3).number_format, DECIMAL)

    def test_sin_precios_de_venta_no_hay_cuadro_de_margen(self):
        datos = [{"date": "2023-01-01", "type": "entrada", "quantity": 10, "unit_cost": 4, "description": "COMPRA 1"},
                 {"date": "2023-01-02", "type": "salida", "quantity": 3, "unit_cost": 0, "description": "VENTA 1"}]
        ws = build_kardex_workbook(compare_methods(datos)).active
        self.assertFalse(any(ws.cell(f, 13).value in ("Ventas", "CV", "MC") for f in range(1, ws.max_row + 1)))

    def test_sin_movimientos_no_falla(self):
        libro = build_kardex_workbook(compare_methods([]))
        self.assertEqual(list(bloques(libro.active)), ["PEPS", "UEPS", "PROMEDIO PONDERADO"])

    def test_se_puede_abrir_el_archivo_guardado(self):
        contenido = bytes_de(build_kardex_workbook(compare_methods(movements())))
        self.assertEqual(load_workbook(io.BytesIO(contenido)).sheetnames, ["CONTROL INVENTARIO"])


class RutasDeDescargaTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        self.client = cliente()
        subir(self.client, ("VALUACION.xlsx", referencia_bytes()))

    def test_descarga_de_los_tres_metodos(self):
        r = self.client.get("/valuation/comparison/excel")
        self.assertEqual(r.status_code, 200)
        self.assertIn("spreadsheetml", r.headers["Content-Type"])
        ws = load_workbook(io.BytesIO(r.data)).active
        self.assertEqual(list(bloques(ws)), ["PEPS", "UEPS", "PROMEDIO PONDERADO"])

    def test_descarga_de_un_metodo(self):
        for ruta, titulo in (("fifo", "PEPS"), ("lifo", "UEPS"), ("average", "PROMEDIO PONDERADO")):
            r = self.client.get(f"/valuation/{ruta}/excel")
            self.assertEqual(r.status_code, 200, ruta)
            self.assertEqual(list(bloques(load_workbook(io.BytesIO(r.data)).active)), [titulo])

    def test_el_excel_descargado_trae_los_totales_correctos(self):
        r = self.client.get("/valuation/comparison/excel")
        ws = load_workbook(io.BytesIO(r.data)).active
        encontrados = bloques(ws)
        orden = sorted(encontrados.items(), key=lambda par: par[1])
        totales = {}
        for posicion, (nombre, fila) in enumerate(orden):
            siguiente = orden[posicion + 1][1] if posicion + 1 < len(orden) else None
            totales[nombre] = total_del_bloque(ws, fila, siguiente)
        self.assertAlmostEqual(totales["PEPS"][1], 73600.00, places=2)
        self.assertAlmostEqual(totales["UEPS"][1], 43558.33, places=2)
        self.assertAlmostEqual(totales["PROMEDIO PONDERADO"][1], 68253.48, places=2)

    def test_pdf_y_pantallas_responden(self):
        self.assertEqual(self.client.get("/valuation/fifo/pdf").status_code, 200)
        for ruta in ("/valuation/fifo", "/valuation/lifo", "/valuation/average", "/valuation/comparison"):
            self.assertEqual(self.client.get(ruta).status_code, 200, ruta)

    def test_pdf_de_los_tres_metodos_y_de_uno_solo(self):
        for ruta in ("/valuation/comparison/pdf", "/valuation/lifo/pdf"):
            r = self.client.get(ruta)
            self.assertEqual(r.status_code, 200, ruta)
            self.assertTrue(r.data.startswith(b"%PDF"), ruta)

    def test_formato_desconocido_redirige(self):
        self.assertEqual(self.client.get("/valuation/comparison/doc").status_code, 302)

    def test_enlaces_antiguos_del_panel_siguen_funcionando(self):
        r = self.client.get("/report/excel")
        self.assertEqual(r.status_code, 302)
        self.assertEqual(self.client.get("/report/excel", follow_redirects=True).status_code, 200)


if __name__ == "__main__":
    unittest.main()
