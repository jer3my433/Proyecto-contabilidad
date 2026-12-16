"""Utilidades compartidas por las pruebas: base de datos temporal, cliente Flask y archivos de ejemplo."""
import io
import os
import re
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

# La base de datos de las pruebas es temporal: nunca se toca inventario.db.
_TMP = tempfile.mkdtemp(prefix="stockline_tests_")
os.environ["STOCKLINE_DB"] = os.path.join(_TMP, "pruebas.db")
os.environ["SECRET_KEY"] = "clave-solo-para-pruebas"

from openpyxl import Workbook, load_workbook  # noqa: E402

import app as stockline  # noqa: E402
import db as basedatos  # noqa: E402
from flask.testing import FlaskClient  # noqa: E402
from valuation import compare_methods  # noqa: E402

REFERENCIA = os.path.join(ROOT, "tests", "fixtures", "VALUACION_DE_INVENTARIOS_referencia.xlsx")


class ClienteConToken(FlaskClient):
    """Cliente de pruebas que agrega el token CSRF de la sesión a cada POST, como lo hace el navegador."""

    def open(self, *args, **kwargs):
        if kwargs.get("method", "GET").upper() == "POST" and not kwargs.pop("sin_token", False):
            with self.session_transaction() as sesion:
                token = sesion.setdefault("csrf", "token-de-pruebas")
            kwargs.setdefault("headers", {})["X-CSRF-Token"] = token
        kwargs.pop("sin_token", None)
        return super().open(*args, **kwargs)


stockline.app.test_client_class = ClienteConToken


def reiniciar_base():
    if os.path.exists(basedatos.DB_PATH):
        os.remove(basedatos.DB_PATH)
    basedatos.init_db()


def cliente(usuario="admin", clave="admin123"):
    stockline.app.config["TESTING"] = True
    client = stockline.app.test_client()
    client.post("/", data={"username": usuario, "password": clave})
    return client


def subir(client, *archivos, metodo="fifo", hoja=None):
    """archivos: tuplas (nombre, bytes). Devuelve los mensajes que muestra la página."""
    data = {"method": metodo, "file": [(io.BytesIO(contenido), nombre) for nombre, contenido in archivos]}
    if hoja:
        data["worksheet"] = hoja
    respuesta = client.post("/upload", data=data, follow_redirects=True, content_type="multipart/form-data")
    html = respuesta.get_data(as_text=True)
    return " ".join(re.findall(r'class="alert[^>]*>(.*?)</', html, re.S))


def movimientos_guardados():
    return basedatos.load_movements()


def resultados():
    """Valuación de los tres métodos con lo que quedó guardado en la base."""
    return {r["method"]: r for r in compare_methods(movimientos_guardados())}


def bytes_de(libro):
    salida = io.BytesIO()
    libro.save(salida)
    return salida.getvalue()


def referencia_bytes():
    with open(REFERENCIA, "rb") as archivo:
        return archivo.read()


def solo_tabla_bytes():
    """El Excel de referencia sin la hoja del enunciado ni las demás (solo la tabla CONTROL INVENTARIO, con valores)."""
    libro = load_workbook(REFERENCIA, data_only=True)
    for nombre in libro.sheetnames:
        if nombre != "CONTROL INVENTARIO":
            del libro[nombre]
    return bytes_de(libro)


def libro_con_enunciado(lineas, hoja="ENUNCIADO"):
    libro = Workbook()
    ws = libro.active
    ws.title = hoja
    for numero, linea in enumerate(lineas, start=1):
        ws.cell(numero, 1, linea)
    return bytes_de(libro)
