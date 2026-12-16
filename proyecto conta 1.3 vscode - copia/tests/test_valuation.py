"""Pruebas del motor de valuación (valuation.py).

Los valores esperados salen del Excel «VALUACIÓN DE INVENTARIOS» (empresa El Gran Gusto, S. A.).
Ejecutar desde la carpeta del proyecto:  py -m unittest discover -s tests -v
"""
import os
import random
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from valuation import compare_methods, evaluate_movements  # noqa: E402

# (fecha, tipo, cantidad, costo unitario, detalle, precio de venta)
GRAN_GUSTO = [
    ("2023-07-01", "entrada", 300, 35000 / 300, "SALDO INVENTARIO", 0),
    ("2023-07-01", "entrada", 215, 222.5, "COMPRA 1", 0),
    ("2023-07-02", "salida", 265, 0, "VENTA 1", 355),
    ("2023-07-05", "salida", 50, 0, "VENTA 2", 355),
    ("2023-07-08", "entrada", 500, 250, "COMPRA 2", 0),
    ("2023-07-09", "salida", 360, 0, "VENTA 3", 375),
    ("2023-07-10", "salida", 75, 0, "VENTA 4", 375),
    ("2023-07-15", "entrada", 240, 265, "COMPRA 3", 0),
    ("2023-07-20", "salida", 100, 0, "VENTA 5", 375),
    ("2023-07-25", "salida", 125, 0, "VENTA 6", 380),
]


def movements(rows=GRAN_GUSTO):
    return [
        {"date": d, "type": t, "quantity": q, "unit_cost": c, "description": n, "sale_price": p}
        for d, t, q, c, n, p in rows
    ]


class ExcelReferenceTests(unittest.TestCase):
    """Cada método debe dar lo mismo que el Excel de referencia."""

    def test_totales_finales_peps(self):
        r = evaluate_movements(movements(), "fifo")
        self.assertAlmostEqual(r["summary"]["final_quantity"], 280)
        self.assertAlmostEqual(r["summary"]["final_value"], 73600.00, places=2)
        self.assertAlmostEqual(r["summary"]["cost_of_sales"], 197837.50, places=2)

    def test_totales_finales_ueps(self):
        r = evaluate_movements(movements(), "lifo")
        self.assertAlmostEqual(r["summary"]["final_quantity"], 280)
        self.assertAlmostEqual(r["summary"]["final_value"], 43558.33, places=2)
        self.assertAlmostEqual(r["summary"]["cost_of_sales"], 227879.17, places=2)

    def test_totales_finales_promedio_ponderado(self):
        r = evaluate_movements(movements(), "average")
        self.assertAlmostEqual(r["summary"]["final_quantity"], 280)
        self.assertAlmostEqual(r["summary"]["final_value"], 68253.48, places=2)
        self.assertAlmostEqual(r["summary"]["cost_of_sales"], 203184.02, places=2)
        self.assertAlmostEqual(r["summary"]["final_unit_cost"], 243.76244489913628, places=9)

    def test_costo_de_cada_venta_peps(self):
        exits = [row["exit_value"] for row in evaluate_movements(movements(), "fifo")["kardex"] if row["type"] == "salida"]
        esperado = [30916.67, 4083.33 + 3337.50, 44500 + 40000, 18750, 25000, 31250]
        for obtenido, valor in zip(exits, esperado):
            self.assertAlmostEqual(obtenido, valor, places=2)

    def test_costo_de_cada_venta_ueps(self):
        exits = [row["exit_value"] for row in evaluate_movements(movements(), "lifo")["kardex"] if row["type"] == "salida"]
        esperado = [47837.50 + 5833.33, 5833.33, 90000, 18750, 26500, 33125]
        for obtenido, valor in zip(exits, esperado):
            self.assertAlmostEqual(obtenido, valor, places=2)

    def test_costo_de_cada_venta_promedio(self):
        exits = [row["exit_value"] for row in evaluate_movements(movements(), "average")["kardex"] if row["type"] == "salida"]
        esperado = [42625.12, 8042.48, 80830.24, 16839.63, 24376.24, 30470.31]
        for obtenido, valor in zip(exits, esperado):
            self.assertAlmostEqual(obtenido, valor, places=2)

    def test_promedio_despues_de_cada_compra(self):
        kardex = evaluate_movements(movements(), "average")["kardex"]
        # COMPRA 1: 515 unidades a Q160.8495...; COMPRA 2: 700 a Q224.5284...; COMPRA 3: 505 a Q243.7624...
        self.assertAlmostEqual(kardex[1]["balance_quantity"], 515)
        self.assertAlmostEqual(kardex[1]["balance_value"] / 515, 160.84951456310679, places=9)
        self.assertAlmostEqual(kardex[4]["balance_quantity"], 700)
        self.assertAlmostEqual(kardex[4]["balance_value"] / 700, 224.52843273231622, places=9)
        self.assertAlmostEqual(kardex[7]["balance_quantity"], 505)
        self.assertAlmostEqual(kardex[7]["balance_value"] / 505, 243.76244489913626, places=9)

    def test_capas_finales_peps(self):
        capas = evaluate_movements(movements(), "fifo")["layers"]
        self.assertEqual([(round(c["quantity"], 2), round(c["unit_cost"], 2)) for c in capas], [(40, 250.0), (240, 265.0)])

    def test_capas_finales_ueps(self):
        capas = evaluate_movements(movements(), "lifo")["layers"]
        self.assertEqual(
            [(round(c["quantity"], 2), round(c["unit_cost"], 2)) for c in capas],
            [(200, 116.67), (65, 250.0), (15, 265.0)],
        )

    def test_resumen_con_saldo_inicial_y_margen(self):
        for metodo, margen in (("fifo", 162112.50), ("lifo", 132070.83), ("average", 156765.98)):
            s = evaluate_movements(movements(), metodo)["summary"]
            self.assertAlmostEqual(s["initial_quantity"], 300)
            self.assertAlmostEqual(s["initial_value"], 35000, places=2)
            self.assertAlmostEqual(s["purchases_quantity"], 955)
            self.assertAlmostEqual(s["purchases_value"], 236437.50, places=2)
            self.assertAlmostEqual(s["available_value"], 271437.50, places=2)
            self.assertAlmostEqual(s["sold_quantity"], 975)
            self.assertAlmostEqual(s["sales_value"], 359950, places=2)
            self.assertAlmostEqual(s["gross_margin"], margen, places=2)

    def test_ecuacion_de_inventario_cuadra(self):
        for resultado in compare_methods(movements()):
            self.assertTrue(resultado["validations"]["equation_balances"], resultado["method"])
            self.assertLess(abs(resultado["summary"]["equation_difference"]), 0.01)

    def test_compare_methods_orden(self):
        self.assertEqual([r["method"] for r in compare_methods(movements())], ["fifo", "lifo", "average"])


class ErroresYBordesTests(unittest.TestCase):
    def test_salida_mayor_a_las_existencias(self):
        datos = movements([("2023-01-01", "entrada", 10, 5, "C", 0), ("2023-01-02", "salida", 11, 0, "V", 9)])
        for metodo in ("fifo", "lifo", "average"):
            with self.assertRaises(ValueError):
                evaluate_movements(datos, metodo)

    def test_salida_antes_de_cualquier_entrada(self):
        with self.assertRaises(ValueError):
            evaluate_movements(movements([("2023-01-02", "salida", 1, 0, "V", 9)]), "fifo")

    def test_metodo_invalido(self):
        with self.assertRaises(ValueError):
            evaluate_movements(movements(), "specific")

    def test_cantidades_negativas(self):
        with self.assertRaises(ValueError):
            evaluate_movements(movements([("2023-01-01", "entrada", -5, 5, "C", 0)]), "fifo")

    def test_vender_exactamente_una_capa(self):
        datos = movements([
            ("2023-01-01", "entrada", 10, 5, "C1", 0), ("2023-01-02", "entrada", 10, 7, "C2", 0),
            ("2023-01-03", "salida", 10, 0, "V1", 9),
        ])
        fifo = evaluate_movements(datos, "fifo")
        lifo = evaluate_movements(datos, "lifo")
        self.assertAlmostEqual(fifo["summary"]["cost_of_sales"], 50)
        self.assertAlmostEqual(fifo["summary"]["final_value"], 70)
        self.assertAlmostEqual(lifo["summary"]["cost_of_sales"], 70)
        self.assertAlmostEqual(lifo["summary"]["final_value"], 50)

    def test_vender_todo_deja_inventario_en_cero(self):
        datos = movements([("2023-01-01", "entrada", 10, 5, "C1", 0), ("2023-01-02", "salida", 10, 0, "V1", 9)])
        for metodo in ("fifo", "lifo", "average"):
            r = evaluate_movements(datos, metodo)
            self.assertAlmostEqual(r["summary"]["final_quantity"], 0)
            self.assertAlmostEqual(r["summary"]["final_value"], 0)
            self.assertEqual(r["layers"], [])

    def test_cantidades_decimales(self):
        datos = movements([("2023-01-01", "entrada", 10.5, 4.25, "C1", 0), ("2023-01-02", "salida", 2.25, 0, "V1", 9)])
        r = evaluate_movements(datos, "fifo")
        self.assertAlmostEqual(r["summary"]["cost_of_sales"], 2.25 * 4.25)
        self.assertAlmostEqual(r["summary"]["final_quantity"], 8.25)

    def test_movimientos_con_cantidad_cero_se_ignoran(self):
        datos = movements([("2023-01-01", "entrada", 10, 5, "C1", 0), ("2023-01-02", "salida", 0, 0, "V0", 0)])
        self.assertEqual(evaluate_movements(datos, "fifo")["validations"]["movements_processed"], 1)

    def test_sin_movimientos(self):
        r = evaluate_movements([], "fifo")
        self.assertEqual(r["kardex"], [])
        self.assertAlmostEqual(r["summary"]["final_value"], 0)

    def test_sin_precio_de_venta_no_hay_margen(self):
        datos = movements([("2023-01-01", "entrada", 10, 5, "C1", 0), ("2023-01-02", "salida", 4, 0, "V1", 0)])
        s = evaluate_movements(datos, "fifo")["summary"]
        self.assertIsNone(s["sales_value"])
        self.assertIsNone(s["gross_margin"])

    def test_solo_el_primer_saldo_es_inventario_inicial(self):
        datos = movements([
            ("2023-01-01", "entrada", 10, 5, "SALDO INVENTARIO", 0),
            ("2023-01-02", "entrada", 10, 6, "Saldo ajustado", 0),
        ])
        s = evaluate_movements(datos, "fifo")["summary"]
        self.assertAlmostEqual(s["initial_quantity"], 10)
        self.assertAlmostEqual(s["purchases_quantity"], 10)

    def test_sin_saldo_inicial_las_entradas_son_compras(self):
        datos = movements([("2023-01-01", "entrada", 10, 5, "COMPRA 1", 0)])
        s = evaluate_movements(datos, "fifo")["summary"]
        self.assertAlmostEqual(s["initial_value"], 0)
        self.assertAlmostEqual(s["purchases_value"], 50)

    def test_precios_constantes_dan_el_mismo_resultado_en_los_tres_metodos(self):
        datos = movements([
            ("2023-01-01", "entrada", 10, 5, "C1", 0), ("2023-01-02", "entrada", 10, 5, "C2", 0),
            ("2023-01-03", "salida", 15, 0, "V1", 9),
        ])
        valores = {round(r["summary"]["final_value"], 6) for r in compare_methods(datos)}
        self.assertEqual(valores, {25.0})

    def test_no_modifica_la_lista_de_entrada(self):
        datos = movements()
        copia = [dict(m) for m in datos]
        compare_methods(datos)
        self.assertEqual(datos, copia)


def referencia_peps(datos):
    """Implementación independiente (colas) para comparar con el motor."""
    capas, costo = [], 0.0
    for m in datos:
        if m["type"] == "entrada":
            capas.append([m["quantity"], m["unit_cost"]])
        else:
            falta = m["quantity"]
            while falta > 1e-9:
                tomar = min(falta, capas[0][0])
                costo += tomar * capas[0][1]
                capas[0][0] -= tomar
                falta -= tomar
                if capas[0][0] <= 1e-9:
                    capas.pop(0)
    return costo, sum(q * c for q, c in capas)


def referencia_ueps(datos):
    capas, costo = [], 0.0
    for m in datos:
        if m["type"] == "entrada":
            capas.append([m["quantity"], m["unit_cost"]])
        else:
            falta = m["quantity"]
            while falta > 1e-9:
                tomar = min(falta, capas[-1][0])
                costo += tomar * capas[-1][1]
                capas[-1][0] -= tomar
                falta -= tomar
                if capas[-1][0] <= 1e-9:
                    capas.pop()
    return costo, sum(q * c for q, c in capas)


def referencia_promedio(datos):
    cantidad = valor = costo = 0.0
    for m in datos:
        if m["type"] == "entrada":
            cantidad += m["quantity"]
            valor += m["quantity"] * m["unit_cost"]
        else:
            salida = m["quantity"] * (valor / cantidad)
            costo += salida
            valor -= salida
            cantidad -= m["quantity"]
    return costo, valor


def datos_aleatorios(semilla):
    azar = random.Random(semilla)
    datos, existencia = [], 0
    for dia in range(1, azar.randint(6, 25)):
        if existencia == 0 or azar.random() < 0.45:
            cantidad = azar.randint(1, 500)
            datos.append({"date": f"2023-03-{dia:02d}", "type": "entrada", "quantity": cantidad,
                          "unit_cost": round(azar.uniform(1, 400), 2), "description": f"C{dia}"})
            existencia += cantidad
        else:
            cantidad = azar.randint(1, existencia)
            datos.append({"date": f"2023-03-{dia:02d}", "type": "salida", "quantity": cantidad,
                          "unit_cost": 0, "description": f"V{dia}"})
            existencia -= cantidad
    return datos


class ContraImplementacionIndependienteTests(unittest.TestCase):
    def test_300_escenarios_aleatorios(self):
        for semilla in range(300):
            datos = datos_aleatorios(semilla)
            for metodo, funcion in (("fifo", referencia_peps), ("lifo", referencia_ueps), ("average", referencia_promedio)):
                costo, final = funcion(datos)
                r = evaluate_movements(datos, metodo)
                self.assertAlmostEqual(r["summary"]["cost_of_sales"], costo, places=4, msg=f"{metodo} semilla {semilla}")
                self.assertAlmostEqual(r["summary"]["final_value"], final, places=4, msg=f"{metodo} semilla {semilla}")
                self.assertTrue(r["validations"]["equation_balances"], f"{metodo} semilla {semilla}")
                comprado = sum(m["quantity"] for m in datos if m["type"] == "entrada")
                vendido = sum(m["quantity"] for m in datos if m["type"] == "salida")
                self.assertAlmostEqual(r["summary"]["final_quantity"], comprado - vendido, places=6)

    def test_las_capas_finales_suman_el_inventario_final(self):
        for semilla in range(100):
            for metodo in ("fifo", "lifo", "average"):
                r = evaluate_movements(datos_aleatorios(semilla), metodo)
                self.assertAlmostEqual(sum(c["quantity"] for c in r["layers"]), r["summary"]["final_quantity"], places=6)
                self.assertAlmostEqual(sum(c["value"] for c in r["layers"]), r["summary"]["final_value"], places=4)


if __name__ == "__main__":
    unittest.main()
