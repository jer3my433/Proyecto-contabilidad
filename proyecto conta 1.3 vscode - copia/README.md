# Stockline

Aplicación Flask para valuar inventarios en quetzales (GTQ/Q) con **PEPS, UEPS y promedio ponderado**: importa Excel, CSV, PDF con texto o imágenes, guarda los movimientos en SQLite y exporta el resultado a Excel (con el diseño de la hoja CONTROL INVENTARIO) y PDF.

## Puesta en marcha en Windows

1. Instala Python 3.11 o posterior y verifica `py --version`.
2. Crea un entorno nuevo (no copies una carpeta `.venv` de otra máquina): `py -m venv .venv`.
3. Actívalo: `.venv\Scripts\Activate.ps1`.
4. Instala dependencias: `py -m pip install -r requirements.txt`.
5. Ejecuta: `py app.py` y abre `http://127.0.0.1:5000`.

La base `inventario.db` y la clave de sesión (`.secret_key`) se crean solas la primera vez. Variables opcionales: `SECRET_KEY`, `PORT`, `STOCKLINE_DB` (ruta de la base) y `STOCKLINE_DEBUG=1` (modo depuración, solo en tu equipo).

Usuarios demo: `admin / admin123`, `analista / analista123` (ambos pueden importar y editar) y `consulta / consulta123` (solo ver y descargar). Cámbialos antes de usar la app con datos reales.

## Cómo se usa

1. **Importar**: sube uno o varios archivos. En Excel con varios ejercicios, elige la hoja que quieras valuar; cada hoja se importa por separado para no mezclar inventarios. Se reconocen tablas de operaciones con encabezados como Fecha, Concepto/Operación, Cantidad y Valor unidad/Precio unitario, tablas de Entradas / Salidas / Inventario final y el enunciado narrativo («El 2 de julio se vendieron 265 unidades a un precio de Q 355»). Si no entiende alguna operación, rechaza el archivo en lugar de valuar mal.
2. **Valuación**: se calculan los tres métodos a la vez desde los movimientos guardados. Si una venta supera las existencias, el cambio se rechaza con un mensaje que indica cuál.
3. **Movimientos**: en la sección *Movimientos* se muestra un Kardex completo por método (PEPS, UEPS y promedio ponderado), con cantidad, costo unitario y valor para entradas, salidas e inventario final. Las salidas se desglosan por capas igual que en el Excel; las cantidades se muestran sin decimales si son unidades enteras y con dos decimales si hay fracciones. Debajo se conserva la tabla base para corregir o eliminar registros; también puedes agregar movimientos desde *Registro manual*. La valuación se recalcula sola.
4. **Reportes**: Excel y PDF de los tres métodos (o de uno), con el cuadro Ventas / CV / MC cuando hay precios de venta.

Importar otro archivo **suma** movimientos a los existentes; usa *Limpiar evaluaciones* antes de cambiar de ejercicio para empezar de cero. Las imágenes JPG y PNG usan Tesseract OCR para leer filas de tablas con fecha, operación, cantidad y precio unitario; instala Tesseract OCR aparte con los datos de idioma `spa` (español) y `eng` (inglés). En una instalación de Windows en la ruta habitual, la aplicación detecta el ejecutable automáticamente; si usas otra ubicación, configura `TESSERACT_CMD` con la ruta a `tesseract.exe` y `TESSDATA_PREFIX` con la carpeta que contiene `spa.traineddata` y `eng.traineddata`. Reinicia la aplicación después de cambiar esas variables. Revisa que la foto esté nítida y que incluya las columnas necesarias.

### Resultados de control: `Valoracion_Inventarios_Corregido_v3.xlsx`

Al importar cada hoja por separado, el Kardex debe cerrar con estos valores; las dos hojas son ejercicios distintos y no se deben combinar:

| Hoja | Método | Unidades finales | Valor final |
|---|---|---:|---:|
| Ejercicio 1 (Junio 2026) | PEPS | 500 | Q 108,500.00 |
| Ejercicio 1 (Junio 2026) | UEPS | 500 | Q 91,500.00 |
| Ejercicio 1 (Junio 2026) | Promedio ponderado | 500 | Q 102,596.15 |
| Ejercicio 2 (Julio-Ago 2026) | PEPS | 400 | Q 75,500.00 |
| Ejercicio 2 (Julio-Ago 2026) | UEPS | 400 | Q 73,750.00 |
| Ejercicio 2 (Julio-Ago 2026) | Promedio ponderado | 400 | Q 75,432.64 |

## Estructura

| Archivo | Contenido |
|---|---|
| `app.py` | Rutas, sesión, permisos y CSRF |
| `valuation.py` | Cálculo de PEPS, UEPS y promedio ponderado |
| `importer.py` | Lectura de archivos y conversión a movimientos |
| `excel_export.py` / `pdf_export.py` | Reportes |
| `db.py` | SQLite (tablas `users` y `movements`) |
| `tests/` | Pruebas automáticas |

## Pruebas

`py -m unittest discover -s tests -v` desde la carpeta del proyecto. Usan una base temporal: no tocan `inventario.db`.
