"""Exportación a Excel con el mismo diseño de la hoja CONTROL INVENTARIO de
VALUACIÓN DE INVENTARIOS: un bloque por método (PEPS, UEPS, Promedio ponderado)
con Entradas / Salidas / Inventario final, y el cuadro Ventas / CV / MC."""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SHEET_TITLE = "CONTROL INVENTARIO"

BLOCK_TITLES = {
    "fifo": ("PEPS", "PRIMERO ENTRAR, PRIMERO EN SALIR"),
    "lifo": ("UEPS", "ULTIMO EN ENTRAR, PRIMERO EN SALIR"),
    "average": ("PROMEDIO PONDERADO", ""),
}
SHORT_TITLES = {"fifo": "PEPS", "lifo": "UEPS", "average": "PP"}

# Colores del tema de Office usados en el Excel original (ya con el tinte aplicado).
COLOR_ENTRADAS = "C55A11"
COLOR_SALIDAS = "548235"
COLOR_INVENTARIO = "2F5597"
COLOR_ETIQUETA = "7F7F7F"
COLOR_SALIDA_FILA = "D9D9D9"
WHITE = "FFFFFF"

CURRENCY = '_-"Q"* #,##0.00_-;\\-"Q"* #,##0.00_-;_-"Q"* "-"??_-;_-@_-'
INTEGER = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-'
DECIMAL = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
DATE_FORMAT = "d-mmm"

MEDIUM = Side(style="medium")
THIN = Side(style="thin")

EPSILON = 1e-9


def _font(bold=False, color="000000"):
    return Font(name="Arial", size=12, bold=bold, color=color)


def _fill(color):
    return PatternFill("solid", fgColor=color)


def _layer_triplet(layer):
    return (layer["quantity"], layer["unit_cost"], layer["value"])


def kardex_rows(row, method):
    """Convierte un movimiento del kardex en las filas visibles del Excel.

    Cada fila es un dict con: date, detail, entry, exit, balance (tripletas
    (cantidad, costo unitario, valor) o None).
    """
    if row["type"] == "entrada":
        layers = row["balance_layers"]
        if method == "average":
            layer = layers[-1] if layers else None
        else:
            layer = max(layers, key=lambda item: item["id"]) if layers else None
        return [{
            "date": None if row.get("is_opening") else row["date"],
            "detail": row["description"],
            "entry": (row["entry_quantity"], row["entry_unit_cost"], row["entry_value"]),
            "exit": None,
            "balance": _layer_triplet(layer) if layer else (0.0, 0.0, 0.0),
        }]

    subrows = []
    touched = set()
    for position, consumed in enumerate(row["consumed_detail"]):
        touched.add(consumed["layer_id"])
        remaining_quantity = consumed["remaining_quantity"]
        remaining_value = consumed["remaining_value"]
        if remaining_quantity > EPSILON:
            balance = (remaining_quantity, remaining_value / remaining_quantity, remaining_value)
        else:
            balance = (0.0, 0.0, 0.0)
        subrows.append({
            "date": row["date"] if position == 0 else None,
            "detail": row["description"],
            "entry": None,
            "exit": (consumed["quantity"], consumed["unit_cost"], consumed["value"]),
            "balance": balance,
        })
    if method != "average":
        # Capas que siguen disponibles y no se tocaron en esta salida.
        for layer in row["balance_layers"]:
            if layer["id"] not in touched and layer["quantity"] > EPSILON:
                subrows.append({"date": None, "detail": None, "entry": None, "exit": None,
                                "balance": _layer_triplet(layer)})
    return subrows


def _uses_fractions(results):
    for result in results:
        for row in result["kardex"]:
            for key in ("entry_quantity", "exit_quantity"):
                if abs(row[key] - round(row[key])) > EPSILON:
                    return True
    return False


def _date_value(value):
    from datetime import datetime
    if not value:
        return None
    if hasattr(value, "strftime"):
        return value
    try:
        return datetime.strptime(str(value)[:10], "%Y-%m-%d")
    except ValueError:
        return str(value)


def _write_block(ws, top, result, quantity_format, show_context_row):
    """Escribe un bloque de método a partir de la fila `top`. Devuelve la fila siguiente libre."""
    method = result["method"]
    title, subtitle = BLOCK_TITLES[method]
    ws.cell(top, 1, title).font = _font(bold=True)
    if subtitle:
        ws.cell(top + 1, 1, subtitle).font = _font()
    row_index = top + 3

    if show_context_row:
        for start, label in ((3, "Materia Prima -MP"), (6, "Producto en Proceso -PP")):
            ws.merge_cells(start_row=row_index, start_column=start, end_row=row_index, end_column=start + 2)
            cell = ws.cell(row_index, start, label)
            cell.font = _font(bold=True)
            cell.alignment = Alignment(horizontal="center")
            for column in range(start, start + 3):
                ws.cell(row_index, column).border = Border(bottom=MEDIUM)
        row_index += 1

    groups = ((3, "Entradas", COLOR_ENTRADAS), (6, "Salidas", COLOR_SALIDAS), (9, "Inventario final", COLOR_INVENTARIO))
    for start, label, color in groups:
        ws.merge_cells(start_row=row_index, start_column=start, end_row=row_index, end_column=start + 2)
        cell = ws.cell(row_index, start, label)
        cell.font = _font(bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center")
        for offset, column in enumerate(range(start, start + 3)):
            target = ws.cell(row_index, column)
            target.fill = _fill(color)
            target.border = Border(top=MEDIUM, left=MEDIUM if offset == 0 else None, right=MEDIUM if offset == 2 else None)
    row_index += 1

    headers = ("Fecha ", "Detalle", "Cant", "PU", "V total", "Cant", "PU", "V total", "Cant", "PU", "V total")
    header_colors = (COLOR_ETIQUETA, COLOR_ETIQUETA) + (COLOR_ENTRADAS,) * 3 + (COLOR_SALIDAS,) * 3 + (COLOR_INVENTARIO,) * 3
    for column, (label, color) in enumerate(zip(headers, header_colors), start=1):
        cell = ws.cell(row_index, column, label)
        cell.font = _font(bold=True, color=WHITE)
        cell.fill = _fill(color)
        cell.alignment = Alignment(horizontal="center")
        cell.border = Border(top=MEDIUM, bottom=THIN,
                             left=MEDIUM if column in (1, 3, 6, 9) else None,
                             right=MEDIUM if column in (2, 5, 8, 11) else None)
    row_index += 1

    first_data_row = row_index
    for kardex_row in result["kardex"]:
        for sub in kardex_rows(kardex_row, method):
            ws.cell(row_index, 1, _date_value(sub["date"])).number_format = DATE_FORMAT
            ws.cell(row_index, 1).alignment = Alignment(horizontal="left")
            ws.cell(row_index, 2, sub["detail"])
            for start, key in ((3, "entry"), (6, "exit"), (9, "balance")):
                triplet = sub[key]
                if triplet is None:
                    continue
                for offset, value in enumerate(triplet):
                    cell = ws.cell(row_index, start + offset, value)
                    cell.number_format = quantity_format if offset == 0 else CURRENCY
            for column in range(1, 12):
                cell = ws.cell(row_index, column)
                cell.font = _font()
                cell.fill = _fill(COLOR_SALIDA_FILA if column in (6, 7, 8) else WHITE)
                cell.border = Border(left=MEDIUM if column in (1, 3, 6, 9) else None,
                                     right=MEDIUM if column in (2, 5, 8, 11) else None)
            row_index += 1
    last_data_row = row_index - 1
    if last_data_row >= first_data_row:
        for column in range(1, 12):
            cell = ws.cell(last_data_row, column)
            border = cell.border
            cell.border = Border(left=border.left, right=border.right, bottom=MEDIUM)

    summary = result["summary"]
    final_quantity = summary["final_quantity"]
    final_value = summary["final_value"]
    ws.cell(row_index, 9, final_quantity).number_format = quantity_format
    ws.cell(row_index, 11, final_value).number_format = CURRENCY
    if method == "average" and final_quantity:
        ws.cell(row_index, 10, final_value / final_quantity).number_format = CURRENCY
    for column in (9, 10, 11):
        ws.cell(row_index, column).font = _font(bold=True)
    return row_index + 3


def _write_sales_summary(ws, top, results, quantity_format):
    """Cuadro de Ventas / CV / MC a la derecha, como en el Excel (columnas L:P)."""
    reference = results[0]
    sales = [row for row in reference["kardex"] if row["type"] == "salida" and row["sale_price"] > 0]
    if not sales or any(result["summary"]["sales_value"] is None for result in results):
        return
    for column, result in enumerate(results, start=14):
        cell = ws.cell(top, column, SHORT_TITLES[result["method"]])
        cell.font = _font()
        cell.alignment = Alignment(horizontal="center")
    row_index = top + 1
    for row in sales:
        ws.cell(row_index, 12, row["exit_quantity"]).number_format = quantity_format
        ws.cell(row_index, 13, row["sale_price"]).number_format = CURRENCY
        ws.cell(row_index, 14, row["sale_value"]).number_format = CURRENCY
        for column in (12, 13, 14):
            ws.cell(row_index, column).font = _font()
        row_index += 1
    labels = (("Ventas", "sales_value", 1), ("CV", "cost_of_sales", -1), ("MC", "gross_margin", 1))
    for label, key, sign in labels:
        ws.cell(row_index, 13, label).font = _font()
        for column, result in enumerate(results, start=14):
            cell = ws.cell(row_index, column, sign * result["summary"][key])
            cell.number_format = CURRENCY
            cell.font = _font()
        row_index += 1
    ws.cell(row_index, 13, "25% de MC").font = _font()
    for column, result in enumerate(results, start=14):
        cell = ws.cell(row_index, column, result["summary"]["gross_margin"] * 0.25)
        cell.number_format = CURRENCY
        cell.font = _font()


def build_kardex_workbook(results):
    """Crea el libro de Excel para una lista de resultados de `evaluate_movements`.

    Con un solo resultado exporta ese método; con los tres, el mismo orden del
    Excel original: PEPS, UEPS y Promedio ponderado.
    """
    order = {"fifo": 0, "lifo": 1, "average": 2}
    results = sorted(results, key=lambda result: order[result["method"]])
    workbook = Workbook()
    ws = workbook.active
    ws.title = SHEET_TITLE
    quantity_format = DECIMAL if _uses_fractions(results) else INTEGER

    row_index = 3
    summary_top = None
    for position, result in enumerate(results):
        if position == 0:
            summary_top = row_index + 5
        row_index = _write_block(ws, row_index, result, quantity_format, show_context_row=result["method"] == "fifo")
    _write_sales_summary(ws, summary_top, results, quantity_format)

    widths = {"A": 15.6, "B": 28.3, "C": 11.6, "D": 13.3, "E": 15.7, "F": 8.5, "G": 12.7, "H": 15.9,
              "I": 9.5, "J": 13.3, "K": 15.7, "L": 11.4, "M": 11.4, "N": 19, "O": 19, "P": 19}
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return workbook
