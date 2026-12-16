"""Exportación a PDF con las mismas columnas y colores del Excel de valuación."""
import io
from datetime import datetime

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from excel_export import BLOCK_TITLES, COLOR_ENTRADAS, COLOR_INVENTARIO, COLOR_SALIDAS, COLOR_ETIQUETA, kardex_rows

HEADERS = ("Fecha", "Detalle", "Cant", "PU", "V total", "Cant", "PU", "V total", "Cant", "PU", "V total")
METHOD_ORDER = {"fifo": 0, "lifo": 1, "average": 2}


def _money(value):
    return "" if value is None else f"Q {value:,.2f}"


def _quantity(value):
    return "" if value is None else f"{value:,.2f}".rstrip("0").rstrip(".")


def _triplet(values):
    if values is None:
        return ["", "", ""]
    quantity, unit_cost, total = values
    return [_quantity(quantity), _money(unit_cost), _money(total)]


def _hex(color):
    return colors.HexColor(f"#{color}")


def _method_table(result):
    rows = [list(HEADERS)]
    for movement in result["kardex"]:
        for sub in kardex_rows(movement, result["method"]):
            date = sub["date"]
            rows.append([date or "", sub["detail"] or ""] + _triplet(sub["entry"]) + _triplet(sub["exit"]) + _triplet(sub["balance"]))
    summary = result["summary"]
    total_row = [""] * 11
    total_row[1] = "SALDO FINAL"
    total_row[8] = _quantity(summary["final_quantity"])
    total_row[9] = _money(summary["final_unit_cost"]) if result["method"] == "average" else ""
    total_row[10] = _money(summary["final_value"])
    rows.append(total_row)
    table = Table(rows, repeatRows=1, colWidths=[44, 92] + [34, 44, 52] * 3)
    last = len(rows) - 1
    table.setStyle(TableStyle([
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 0), (1, 0), _hex(COLOR_ETIQUETA)),
        ("BACKGROUND", (2, 0), (4, 0), _hex(COLOR_ENTRADAS)),
        ("BACKGROUND", (5, 0), (7, 0), _hex(COLOR_SALIDAS)),
        ("BACKGROUND", (8, 0), (10, 0), _hex(COLOR_INVENTARIO)),
        ("BACKGROUND", (5, 1), (7, last - 1), colors.HexColor("#D9D9D9")),
        ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
        ("LINEAFTER", (1, 0), (1, last), 0.8, colors.black),
        ("LINEAFTER", (4, 0), (4, last), 0.8, colors.black),
        ("LINEAFTER", (7, 0), (7, last), 0.8, colors.black),
        ("LINEBELOW", (0, last - 1), (-1, last - 1), 0.8, colors.black),
        ("FONTNAME", (0, last), (-1, last), "Helvetica-Bold"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ]))
    return table


def _comparison_table(results):
    rows = [["Método", "Unidades finales", "Costo unitario", "Costo de ventas", "Inventario final", "Margen de contribución"]]
    for result in results:
        s = result["summary"]
        margin = s["gross_margin"]
        rows.append([BLOCK_TITLES[result["method"]][0], _quantity(s["final_quantity"]), _money(s["final_unit_cost"]),
                     _money(s["cost_of_sales"]), _money(s["final_value"]), _money(margin) if margin is not None else "—"])
    table = Table(rows, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f3a3d")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
    ]))
    return table


def build_kardex_pdf(results):
    """PDF con el kardex de cada método recibido (uno o los tres) y, si son varios, un cuadro comparativo."""
    results = sorted(results, key=lambda result: METHOD_ORDER[result["method"]])
    styles = getSampleStyleSheet()
    output = io.BytesIO()
    document = SimpleDocTemplate(output, pagesize=landscape(letter), leftMargin=30, rightMargin=30, topMargin=30, bottomMargin=30,
                                 title="Valuación de inventarios")
    story = [
        Paragraph("Valuación de inventarios", styles["Title"]),
        Paragraph(f"Reporte generado: {datetime.now():%d/%m/%Y %H:%M} · Moneda: quetzales (Q)", styles["Normal"]),
        Spacer(1, 10),
    ]
    if len(results) > 1:
        story += [_comparison_table(results), Spacer(1, 6)]
    for position, result in enumerate(results):
        title, subtitle = BLOCK_TITLES[result["method"]]
        if position or len(results) > 1:
            story.append(PageBreak())
        story += [Paragraph(f"{title}" + (f" · {subtitle.capitalize()}" if subtitle else ""), styles["Heading2"]), _method_table(result)]
    document.build(story)
    output.seek(0)
    return output
