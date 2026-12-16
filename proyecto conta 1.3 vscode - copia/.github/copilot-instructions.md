# Stockline

- Proyecto Flask con SQLite y plantillas Jinja.
- Mantener los roles `admin`, `analyst` y `viewer`.
- Las valuaciones admitidas son `fifo` (PEPS), `lifo` (UEPS) y `average` (promedio ponderado), calculadas en `valuation.py` a partir de la tabla `movements`.
- Todo formulario POST lleva `csrf_token`.
- Verificaciones: `py -m unittest discover -s tests` y `py app.py`.
