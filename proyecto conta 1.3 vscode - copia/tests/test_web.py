"""Pruebas de la aplicación web: acceso, permisos, CSRF, panel y edición de movimientos."""
import os
import re
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from helpers import cliente, movimientos_guardados, referencia_bytes, reiniciar_base, stockline, subir  # noqa: E402
from excel_export import kardex_rows  # noqa: E402
from valuation import compare_methods  # noqa: E402


def html(respuesta):
    return respuesta.get_data(as_text=True)


class AccesoTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()

    def test_sin_sesion_redirige_al_login(self):
        c = stockline.app.test_client()
        for ruta in ("/dashboard", "/valuation/fifo", "/valuation/comparison", "/valuation/comparison/excel", "/api/summary", "/report/excel"):
            r = c.get(ruta)
            self.assertEqual(r.status_code, 302, ruta)
            self.assertTrue(r.headers["Location"].endswith("/"), ruta)

    def test_login_correcto_e_incorrecto(self):
        c = stockline.app.test_client()
        self.assertIn("Usuario o clave incorrectos", html(c.post("/", data={"username": "admin", "password": "mala"}, follow_redirects=True)))
        self.assertEqual(c.post("/", data={"username": "admin", "password": "admin123"}).status_code, 302)
        self.assertEqual(c.get("/dashboard").status_code, 200)

    def test_logout_cierra_la_sesion(self):
        c = cliente()
        c.get("/logout")
        self.assertEqual(c.get("/dashboard").status_code, 302)

    def test_la_pagina_de_login_incluye_token_csrf(self):
        self.assertRegex(html(stockline.app.test_client().get("/")), r'name="csrf_token" value="[0-9a-f]{32}"')


class CsrfTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        self.c = cliente()

    def test_post_sin_token_se_rechaza(self):
        for ruta in ("/reset-evaluations", "/upload", "/movements/manual", "/movements/1", "/movements/1/delete"):
            self.assertEqual(self.c.post(ruta, sin_token=True).status_code, 400, ruta)

    def test_post_con_token_falso_se_rechaza(self):
        self.assertEqual(self.c.post("/reset-evaluations", sin_token=True, headers={"X-CSRF-Token": "falso"}).status_code, 400)

    def test_el_panel_incluye_el_token_en_cada_formulario(self):
        subir(self.c, ("v.xlsx", referencia_bytes()))
        pagina = html(self.c.get("/dashboard"))
        for formulario in re.findall(r"<form.*?</form>", pagina, re.S):
            if 'method="post"' in formulario:
                self.assertIn('name="csrf_token"', formulario)


class PermisosTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        admin = cliente()
        subir(admin, ("v.xlsx", referencia_bytes()))
        self.viewer = cliente("consulta", "consulta123")
        self.analista = cliente("analista", "analista123")

    def test_consulta_no_puede_modificar(self):
        for ruta in ("/reset-evaluations", "/upload", "/movements/manual", "/movements/1", "/movements/1/delete"):
            self.assertEqual(self.viewer.post(ruta).status_code, 302, ruta)
        self.assertEqual(len(movimientos_guardados()), 10)

    def test_consulta_si_puede_ver_y_descargar(self):
        for ruta in ("/dashboard", "/valuation/fifo", "/valuation/comparison", "/valuation/comparison/excel", "/valuation/comparison/pdf", "/api/summary"):
            self.assertEqual(self.viewer.get(ruta).status_code, 200, ruta)

    def test_consulta_no_ve_controles_de_edicion(self):
        pagina = html(self.viewer.get("/dashboard"))
        self.assertNotIn("Limpiar evaluaciones", pagina)
        self.assertNotIn('name="file"', pagina)
        self.assertNotIn("save-button", pagina)

    def test_analista_si_puede_modificar(self):
        self.assertEqual(self.analista.post("/reset-evaluations").status_code, 302)
        self.assertEqual(movimientos_guardados(), [])


class PanelTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        self.c = cliente()
        subir(self.c, ("v.xlsx", referencia_bytes()))

    def test_el_panel_muestra_el_inventario_final_de_los_tres_metodos(self):
        pagina = html(self.c.get("/dashboard"))
        for valor in ("Q 73600.00", "Q 43558.33", "Q 68253.48"):
            self.assertIn(valor, pagina)

    def test_movimientos_muestra_un_kardex_completo_por_metodo(self):
        pagina = html(self.c.get("/dashboard/inventario"))
        for titulo in ("Método PEPS", "Método UEPS", "Promedio ponderado"):
            self.assertIn(titulo, pagina)
        for grupo in ("Entradas", "Salidas", "Inventario final"):
            self.assertEqual(pagina.count(f'<th colspan="3">{grupo}</th>'), 3)
        for columna in ("Cantidad", "Costo unitario", "Valor"):
            self.assertGreaterEqual(pagina.count(f"<th>{columna}</th>"), 9)
        self.assertIn("Movimientos originales · editar registro", pagina)
        self.assertIn("Q 73600.00", pagina)
        self.assertIn("Q 43558.33", pagina)
        self.assertIn("Q 68253.48", pagina)

    def test_filas_del_kardex_web_coinciden_con_las_filas_del_excel(self):
        pagina = html(self.c.get("/dashboard/inventario"))
        sections = re.findall(r'<article class="panel method-kardex">(.*?)</article>', pagina, re.S)
        results = compare_methods(movimientos_guardados())

        self.assertEqual(len(sections), len(results))
        for section, result in zip(sections, results):
            body = re.search(r"<tbody>(.*?)</tbody>", section, re.S).group(1)
            actual_rows = len(re.findall(r"<tr>", body))
            expected_rows = sum(
                len(kardex_rows(movement, result["method"]))
                for movement in result["kardex"]
            )
            self.assertEqual(actual_rows, expected_rows, result["method"])

    def test_reportes_ofrece_archivos_individuales_por_metodo(self):
        pagina = html(self.c.get("/dashboard/reportes"))
        comparacion = html(self.c.get("/valuation/comparison"))
        for metodo in ("fifo", "lifo", "average"):
            for formato in ("excel", "pdf"):
                ruta = f"/valuation/{metodo}/{formato}"
                self.assertIn(f'href="{ruta}"', pagina)
                self.assertIn(f'href="{ruta}"', comparacion)
        self.assertNotIn("Excel · tres métodos", pagina)
        self.assertNotIn("Excel (PEPS, UEPS y Promedio)", comparacion)

    def test_las_secciones_responden(self):
        for seccion in ("resumen", "inventario", "importar", "manual", "reportes"):
            self.assertEqual(self.c.get(f"/dashboard/{seccion}").status_code, 200, seccion)
        self.assertEqual(self.c.get("/dashboard/inexistente").status_code, 302)

    def test_los_campos_de_la_tabla_estan_asociados_a_un_formulario_valido(self):
        """Regresión: los <form> estaban dentro de <tr>, el navegador los descartaba y guardar filas no funcionaba."""
        pagina = html(self.c.get("/dashboard/inventario"))
        self.assertNotRegex(pagina, r"<tr>\s*<form")
        ids = set(re.findall(r'<form id="(mov-\d+)"', pagina))
        usados = set(re.findall(r'form="(mov-\d+)"', pagina))
        self.assertEqual(len(ids), 10)
        self.assertEqual(usados, ids)

    def test_api_resumen(self):
        datos = self.c.get("/api/summary").get_json()
        self.assertEqual(datos["movements"], 10)
        self.assertIsNone(datos["error"])
        self.assertAlmostEqual(datos["methods"]["lifo"]["final_value"], 43558.33, places=2)

    def test_limpiar_borra_todo(self):
        self.c.post("/reset-evaluations")
        self.assertEqual(movimientos_guardados(), [])
        self.assertEqual(self.c.get("/dashboard").status_code, 200)

    def test_sin_datos_el_panel_y_los_reportes_no_fallan(self):
        self.c.post("/reset-evaluations")
        for ruta in ("/dashboard", "/valuation/fifo", "/valuation/comparison", "/valuation/comparison/excel", "/valuation/comparison/pdf", "/valuation/average/excel"):
            self.assertEqual(self.c.get(ruta).status_code, 200, ruta)


class EdicionDeMovimientosTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        self.c = cliente()
        subir(self.c, ("v.xlsx", referencia_bytes()))

    def buscar(self, detalle):
        return next(m for m in movimientos_guardados() if m["description"] == detalle)

    def mensaje(self, respuesta):
        return " ".join(re.findall(r'class="alert[^>]*>(.*?)</', html(respuesta), re.S))

    def test_agregar_una_compra_cambia_la_valuacion(self):
        r = self.c.post("/movements/manual", data={"type": "entrada", "description": "COMPRA 4", "date": "2023-07-26",
                                                   "quantity": "10", "amount": "300"}, follow_redirects=True)
        self.assertIn("Movimiento agregado", self.mensaje(r))
        self.assertEqual(len(movimientos_guardados()), 11)
        self.assertIn("Q 76600.00", html(self.c.get("/dashboard")))  # PEPS: 73,600 + 3,000

    def test_agregar_una_venta_mayor_a_las_existencias_se_rechaza(self):
        r = self.c.post("/movements/manual", data={"type": "salida", "description": "VENTA 7", "date": "2023-07-26",
                                                   "quantity": "281", "amount": "400"}, follow_redirects=True)
        self.assertIn("No se guardó el cambio", self.mensaje(r))
        self.assertEqual(len(movimientos_guardados()), 10)

    def test_datos_invalidos_se_rechazan_sin_error_500(self):
        for datos in ({"quantity": "abc", "amount": "5"}, {"quantity": "0", "amount": "5"}, {"quantity": "5", "amount": "-1"}, {"quantity": "", "amount": ""}):
            r = self.c.post("/movements/manual", data={"type": "entrada", "date": "2023-07-26", **datos}, follow_redirects=True)
            self.assertEqual(r.status_code, 200, datos)
        self.assertEqual(len(movimientos_guardados()), 10)

    def test_editar_la_cantidad_de_una_compra(self):
        compra = self.buscar("COMPRA 3")
        self.c.post(f"/movements/{compra['id']}", data={"type": "entrada", "description": "COMPRA 3", "date": "2023-07-15",
                                                        "quantity": "300", "amount": "265"})
        self.assertEqual(self.buscar("COMPRA 3")["quantity"], 300)
        self.assertIn("Q 89500.00", html(self.c.get("/dashboard")))  # PEPS: 10,000 + 300 x 265

    def test_editar_una_compra_para_dejar_ventas_sin_existencias_se_rechaza(self):
        compra = self.buscar("COMPRA 1")
        r = self.c.post(f"/movements/{compra['id']}", data={"type": "entrada", "description": "COMPRA 1", "date": "2023-07-01",
                                                            "quantity": "1", "amount": "222.5"}, follow_redirects=True)
        self.assertIn("No se guardó el cambio", self.mensaje(r))
        self.assertEqual(self.buscar("COMPRA 1")["quantity"], 215)

    def test_eliminar_una_venta(self):
        venta = self.buscar("VENTA 6")
        r = self.c.post(f"/movements/{venta['id']}/delete", follow_redirects=True)
        self.assertIn("Movimiento eliminado", self.mensaje(r))
        self.assertEqual(len(movimientos_guardados()), 9)

    def test_eliminar_una_compra_que_dejaria_ventas_sin_existencias_se_rechaza(self):
        compra = self.buscar("COMPRA 1")
        r = self.c.post(f"/movements/{compra['id']}/delete", follow_redirects=True)
        self.assertIn("No se guardó el cambio", self.mensaje(r))
        self.assertEqual(len(movimientos_guardados()), 10)

    def test_movimiento_inexistente(self):
        r = self.c.post("/movements/9999", data={"type": "entrada", "quantity": "1", "amount": "1", "date": "2023-07-01"}, follow_redirects=True)
        self.assertIn("ya no existe", self.mensaje(r))


class ImportacionRechazadaTests(unittest.TestCase):
    def setUp(self):
        reiniciar_base()
        self.c = cliente()

    def test_sin_archivo(self):
        r = self.c.post("/upload", follow_redirects=True)
        self.assertIn("Selecciona uno o varios archivos", html(r))

    def test_archivo_de_formato_no_compatible(self):
        mensaje = subir(self.c, ("notas.txt", b"hola"))
        self.assertIn("Formato no compatible", mensaje)

    def test_excel_corrupto_no_cae(self):
        mensaje = subir(self.c, ("roto.xlsx", b"esto no es un excel"))
        self.assertNotEqual(mensaje, "")
        self.assertEqual(movimientos_guardados(), [])

    def test_una_importacion_fallida_no_deja_datos_a_medias(self):
        subir(self.c, ("v.xlsx", referencia_bytes()))
        subir(self.c, ("malo.csv", b"fecha,tipo,detalle,cantidad,costo unitario\n2024-01-01,venta,VENTA X,99999,0\n"))
        self.assertEqual(len(movimientos_guardados()), 10)


class SeguridadTests(unittest.TestCase):
    def test_la_clave_de_sesion_no_es_la_de_ejemplo(self):
        self.assertNotIn("cambia-esta-clave", stockline.app.config["SECRET_KEY"])
        self.assertGreaterEqual(len(stockline.app.config["SECRET_KEY"]), 16)

    def test_cookie_de_sesion_httponly_y_samesite(self):
        self.assertTrue(stockline.app.config["SESSION_COOKIE_HTTPONLY"])
        self.assertEqual(stockline.app.config["SESSION_COOKIE_SAMESITE"], "Lax")

    def test_el_modo_debug_esta_apagado_por_defecto(self):
        with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "app.py"), encoding="utf8") as archivo:
            codigo = archivo.read()
        self.assertNotIn("debug=True", codigo)

    def test_descripciones_con_html_se_escapan(self):
        reiniciar_base()
        c = cliente()
        c.post("/movements/manual", data={"type": "entrada", "description": "<script>alert(1)</script>", "date": "2023-07-26",
                                          "quantity": "10", "amount": "5"})
        pagina = html(c.get("/dashboard/inventario"))
        self.assertNotIn("<script>alert(1)</script>", pagina)
        self.assertIn("&lt;script&gt;", pagina)


if __name__ == "__main__":
    unittest.main()
