"""Lectura de archivos (Excel, CSV, PDF, imagen) y conversión de sus filas en movimientos de inventario.

Este módulo no conoce Flask ni la base de datos: recibe archivos y devuelve datos, por lo que
se puede probar de forma aislada.
"""
import csv
import io
import os
import re
import shutil
import unicodedata
from datetime import datetime

from openpyxl import load_workbook

from valuation import normalize_movement_type

try:
    import pandas as pd
except ImportError:  # pragma: no cover - dependencia opcional
    pd = None

try:
    from pypdf import PdfReader
except ImportError:  # pragma: no cover
    PdfReader = None

try:
    from PIL import Image
    import pytesseract
except ImportError:  # pragma: no cover
    Image = None
    pytesseract = None

MONTHS_PATTERN = "enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre"
NUMBER_PATTERN = r"(\d[\d.,]*\d|\d)"


def normalize_date(value):
    """Devuelve la fecha como AAAA-MM-DD para que el orden cronológico sea correcto."""
    if value is None or value == "":
        return ""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    for date_format in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, date_format).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return text


def normalize_column(value):
    normalized = unicodedata.normalize("NFKD", str(value or ""))
    normalized = "".join(character for character in normalized if not unicodedata.combining(character))
    return re.sub(r"[^a-z0-9]+", "", normalized.lower())


def normalize_row(row):
    aliases = {
        "sku": {"sku", "codigo", "codigoproducto", "cod"},
        "description": {"description", "descripcion", "producto", "articulo", "nombre", "detalle"},
        "date": {"date", "fecha"},
        "movement_type": {"type", "tipo", "movimiento", "concepto"},
        "quantity": {"quantity", "cantidad", "cant", "existencia", "unidades", "stock"},
        "inventory_final": {"inventariofinal"},
        "unit_cost": {"unitcost", "costounitario", "costeunitario", "precio", "preciounitario", "costo", "pu"},
        "total_value": {"vtotal", "valortotal", "valorinventario", "total"},
    }
    normalized = {normalize_column(key): value for key, value in row.items() if key is not None}
    result = {}
    for field, names in aliases.items():
        result[field] = next(
            (value for key, value in normalized.items() if key in names or any(name in key for name in names)),
            "",
        )
    if not has_value(result["description"]):
        ignored_keys = {
            "sku", "codigo", "codigoproducto", "cod", "quantity", "cantidad", "cant",
            "existencia", "unidades", "stock", "inventariofinal", "salidas", "entradas",
            "fecha", "type", "tipo", "movimiento", "concepto", "pu", "unitcost", "costounitario", "costeunitario", "precio",
            "preciounitario", "costo", "vtotal", "valortotal", "valorinventario", "total",
        }
        result["description"] = next(
            (value for key, value in normalized.items() if normalize_column(key) not in ignored_keys and has_value(value)),
            "",
        )
    if not str(result["quantity"]).strip() and str(result["inventory_final"]).strip():
        result["quantity"] = result["inventory_final"]
    result["movement_type"] = result.get("movement_type") or "entrada"
    return result


def has_value(value):
    if value is None:
        return False
    if isinstance(value, float) and pd is not None and pd.isna(value):
        return False
    return bool(str(value).strip())


def parse_number(value, field_name):
    text = "" if value is None else str(value).strip().replace("Q", "").replace("$", "").replace(" ", "")
    if not text:
        raise ValueError(f"La columna {field_name} está vacía en una fila del archivo.")
    if "," in text and "." in text:
        text = text.replace(",", "") if text.rfind(".") > text.rfind(",") else text.replace(".", "").replace(",", ".")
    elif "," in text:
        parts = text.split(",")
        text = "".join(parts) if len(parts) > 1 and len(parts[-1]) == 3 else text.replace(",", ".")
    try:
        return float(text)
    except ValueError as error:
        raise ValueError(f"La columna {field_name} contiene un número inválido: {value}") from error


def parse_upload(file, sheet_name=None):
    filename = file.filename.lower()
    if filename.endswith((".xlsx", ".xls")):
        if pd is None:
            raise ValueError("Instala pandas y openpyxl para importar archivos Excel.")
        if filename.endswith(".xlsx"):
            content = file.stream.read()
            workbook = load_workbook(io.BytesIO(content), data_only=True, read_only=True)
            candidates = []
            narrative_cells = []
            reference_dates = []
            preferred_reference_dates = []
            for worksheet in workbook.worksheets:
                if sheet_name and worksheet.title != sheet_name:
                    continue
                values = list(worksheet.iter_rows(values_only=True))
                narrative_cells.extend(str(value) for row in values for value in row if isinstance(value, str))
                dates = [value.strftime("%Y-%m-%d") for row in values for value in row if hasattr(value, "strftime")]
                reference_dates.extend(dates)
                if normalize_column(worksheet.title) == "controlinventario":
                    preferred_reference_dates.extend(dates)
                candidate = _parse_inventory_table(values, worksheet.title)
                if candidate:
                    candidate["sheet_name"] = worksheet.title
                    candidates.append(candidate)
            workbook.close()
            if sheet_name and not candidates and not narrative_cells:
                raise ValueError(f"No encontré operaciones reconocibles en la hoja «{sheet_name}».")
            operation_candidates = [candidate for candidate in candidates if candidate["is_operation_table"]]
            if not sheet_name and len(operation_candidates) > 1:
                names = ", ".join(f"«{candidate['sheet_name']}»" for candidate in operation_candidates)
                raise ValueError(f"El archivo contiene varios ejercicios ({names}). Selecciona una sola hoja para importarla.")
            if operation_candidates:
                candidates = operation_candidates
            reference_date = min(preferred_reference_dates or reference_dates) if preferred_reference_dates or reference_dates else ""
            narrative_records = _parse_narrative_movements(narrative_cells, reference_date)
            narrative_gap = _narrative_unparsed_count(narrative_cells, narrative_records)
            if len(narrative_records) > 1 and not narrative_gap:
                return narrative_records
            if narrative_gap and not candidates:
                raise ValueError(f"No pude interpretar {narrative_gap} operación(es) del enunciado, así que no se importó para evitar una valuación incorrecta. Revisa que cada una indique fecha, unidades y precio (por ejemplo: «El 2 de julio se vendieron 265 unidades a un precio de Q 355»).")
            if narrative_gap:
                narrative_records = []
            if candidates:
                return max(candidates, key=lambda candidate: candidate["score"])["records"]
            if narrative_records:
                return narrative_records
            raise ValueError("No encontré una tabla de inventario ni operaciones reconocibles en las hojas del Excel.")
        workbook_frames = pd.read_excel(file, header=None, sheet_name=None)
        for worksheet_name, raw_frame in workbook_frames.items():
            if sheet_name and worksheet_name != sheet_name:
                continue
            values = [tuple(row) for row in raw_frame.fillna("").itertuples(index=False, name=None)]
            candidate = _parse_inventory_table(values, worksheet_name)
            if candidate:
                return candidate["records"]
        raise ValueError("No se encontró una tabla con columnas de cantidad y costo en las hojas del Excel.")
    if filename.endswith(".csv"):
        text = file.stream.read().decode("utf-8-sig")
        first_line = text.splitlines()[0] if text.splitlines() else ""
        delimiter = ";" if ";" in first_line else "\t" if "\t" in first_line else ","
        records = []
        for row_number, row in enumerate(csv.DictReader(io.StringIO(text), delimiter=delimiter), start=2):
            normalized_row = normalize_row(row)
            normalized_row["_source_row"] = row_number
            records.append(normalized_row)
        return records
    if filename.endswith((".png", ".jpg", ".jpeg")):
        return parse_image_with_ocr(file)
    if filename.endswith(".pdf"):
        if PdfReader is None:
            raise ValueError("Para leer PDF instala la dependencia pypdf con: py -m pip install -r requirements.txt")
        text = "\n".join(page.extract_text() or "" for page in PdfReader(file.stream).pages)
        records = _parse_narrative_movements(text.splitlines())
        pdf_gap = _narrative_unparsed_count(text.splitlines(), records)
        if pdf_gap:
            raise ValueError(f"No pude interpretar {pdf_gap} operación(es) del PDF, así que no se importó para evitar una valuación incorrecta.")
        if records:
            return records
        raise ValueError("El PDF no contiene texto de operaciones legible. Si es escaneado, conviértelo a imagen para usar OCR.")
    raise ValueError("Formato no compatible. Usa CSV, Excel, PDF o una imagen.")


def available_excel_sheets(file):
    """Hojas con movimientos que pueden seleccionarse al importar un libro Excel."""
    if not file.filename.lower().endswith(".xlsx"):
        return []
    content = file.stream.read()
    file.stream.seek(0)
    workbook = load_workbook(io.BytesIO(content), data_only=True, read_only=True)
    candidates = []
    try:
        for worksheet in workbook.worksheets:
            values = list(worksheet.iter_rows(values_only=True))
            candidate = _parse_inventory_table(values, worksheet.title)
            if candidate:
                candidates.append({
                    "name": worksheet.title,
                    "movements": len(candidate["records"]),
                    "is_operation_table": candidate["is_operation_table"],
                })
    finally:
        workbook.close()
    operation_sheets = [candidate for candidate in candidates if candidate["is_operation_table"]]
    sheets = operation_sheets or candidates
    return [{"name": candidate["name"], "movements": candidate["movements"]} for candidate in sheets]


def _parse_inventory_table(values, sheet_name):
    candidates = []
    sheet_key = normalize_column(sheet_name)
    headers_found = []
    for header_index, header in enumerate(values):
        headers = [normalize_column(value) for value in header]
        detail_index = next((index for index, value in enumerate(headers) if value in {
            "detalle", "description", "descripcion", "concepto", "operacion", "tipo", "movimiento",
        }), None)
        if detail_index is None:
            continue
        operation_index = next((index for index, value in enumerate(headers) if value in {
            "concepto", "operacion", "tipo", "movimiento",
        }), None)
        quantity_columns = [index for index, value in enumerate(headers) if value in {"cant", "cantidad", "quantity", "unidades", "existencia"}]
        cost_columns = [index for index, value in enumerate(headers) if value in {
            "pu", "unitcost", "costounitario", "costeunitario", "costo", "preciounitario",
            "preciounitarioq", "valorunidad", "valorunidadq", "valorunitario", "valorunitarioq",
        }]
        if not quantity_columns or not cost_columns:
            continue
        pairs = [(quantity_index, next((index for index in cost_columns if index > quantity_index), None)) for quantity_index in quantity_columns]
        pairs = [(quantity_index, cost_index) for quantity_index, cost_index in pairs if cost_index is not None]
        if not pairs:
            continue
        date_index = next((index for index, value in enumerate(headers) if value in {"fecha", "date"}), None)
        total_columns = [index for index, value in enumerate(headers) if value in {
            "vtotal", "valortotal", "valortotalq", "total",
        }]
        headers_found.append((header_index, detail_index, operation_index, date_index, pairs, total_columns))
    for header_position, (header_index, detail_index, operation_index, date_index, pairs, total_columns) in enumerate(headers_found):
        end_index = headers_found[header_position + 1][0] if header_position + 1 < len(headers_found) else len(values)
        records = []
        last_date = ""
        last_description = ""
        counters = {"entrada": 0, "salida": 0}
        for row_number, row in enumerate(values[header_index + 1 : end_index], start=header_index + 2):
            if not any(value is not None and str(value).strip() for value in row):
                continue
            if detail_index >= len(row):
                continue
            description = row[detail_index]
            date = row[date_index] if date_index is not None and date_index < len(row) else ""
            if hasattr(date, "strftime"):
                date = date.strftime("%Y-%m-%d")
            if date:
                last_date = date
            else:
                date = last_date
            if description:
                last_description = str(description).strip()
            movement = None
            operation = row[operation_index] if operation_index is not None and operation_index < len(row) else None
            if operation_index is not None:
                movement_type = _operation_movement_type(operation)
                if movement_type is None:
                    continue
                pair_options = [(0, pairs[0])] if pairs else []
            else:
                pair_options = list(enumerate(pairs[:2]))
            for pair_index, (quantity_index, cost_index) in pair_options:
                quantity = row[quantity_index] if quantity_index < len(row) else None
                cost = row[cost_index] if cost_index < len(row) else None
                if not _is_positive_number(quantity):
                    continue
                total_index = total_columns[pair_index] if pair_index < len(total_columns) else None
                total_value = row[total_index] if total_index is not None and total_index < len(row) else ""
                if operation_index is not None:
                    if _is_opening_operation(operation):
                        detail = "SALDO INVENTARIO"
                    else:
                        counters[movement_type] += 1
                        label = "VENTA" if movement_type == "salida" else "COMPRA"
                        detail = f"{label} {counters[movement_type]}"
                    unit_cost = cost if movement_type == "entrada" else 0
                    sale_price = cost if movement_type == "salida" else 0
                else:
                    movement_type = "entrada" if pair_index == 0 else "salida"
                    detail = str(description or last_description or "Movimiento").strip()
                    unit_cost = cost if cost is not None else ""
                    sale_price = 0
                movement = {
                    "sku": "",
                    "description": detail,
                    "date": date,
                    "movement_type": movement_type,
                    "quantity": quantity,
                    "unit_cost": unit_cost,
                    "sale_price": sale_price,
                    "total_value": total_value,
                    "_source_row": f"{sheet_name}!{row_number}",
                }
                break
            if movement:
                records.append(movement)
        first_date = min((record["date"] for record in records if record["date"]), default="")
        for record in records:
            if not record["date"]:
                record["date"] = first_date
        records = _merge_split_exits(records)
        if records:
            is_operation_table = operation_index is not None
            priority = 1000 if is_operation_table else 100 if sheet_key == "controlinventario" else 50 if "controlinventario" in sheet_key else 0
            candidates.append({
                "records": records,
                "score": priority + len(records),
                "is_operation_table": is_operation_table,
            })
    return max(candidates, key=lambda candidate: candidate["score"]) if candidates else None


def _operation_movement_type(value):
    operation = normalize_column(value)
    if operation.startswith(("venta", "salida")):
        return "salida"
    if operation.startswith(("compra", "entrada", "inv inicial", "invinicial", "inventarioinicial", "saldo", "ingreso")):
        return "entrada"
    return None


def _is_opening_operation(value):
    operation = normalize_column(value)
    return operation.startswith(("inv inicial", "invinicial", "inventarioinicial", "saldo inicial", "saldoinicial"))


def _parse_ocr_table_line(line, counters, source_row):
    date_match = re.search(r"(?<!\d)(\d(?:\s*\d)?)\s*[/-]\s*(\d(?:\s*\d)?)\s*[/-]\s*(20\d{2})(?!\d)", line)
    operation_match = re.search(
        r"\b(?:inv(?:entario)?\s*\.?\s*inicial|inventario\s+inicial|compra|venta|entrada|salida|saldo\s+inicial)\b",
        line,
        re.IGNORECASE,
    )
    if not date_match or not operation_match:
        return None

    operation = operation_match.group(0)
    movement_type = _operation_movement_type(operation)
    if movement_type is None:
        return None
    without_date = line[:date_match.start()] + line[date_match.end():]
    numbers = re.findall(r"\d[\d.,]*", without_date)
    numbers = [number.rstrip(".") for number in numbers]
    if len(numbers) < 2:
        return None
    try:
        quantity = parse_number(numbers[0], "Cantidad")
        unit_value = parse_number(numbers[1], "Precio unitario")
        if quantity <= 0 or unit_value < 0:
            return None
        if len(numbers) >= 3:
            total_value = parse_number(numbers[2], "Valor total")
            if total_value >= 0 and quantity:
                unit_value = total_value / quantity
    except ValueError:
        return None

    opening = _is_opening_operation(operation)
    if opening:
        description = "SALDO INVENTARIO"
    else:
        counters[movement_type] += 1
        label = "VENTA" if movement_type == "salida" else "COMPRA"
        description = f"{label} {counters[movement_type]}"
    day, month, year = (re.sub(r"\s+", "", value) for value in date_match.groups())
    return {
        "sku": "",
        "description": description,
        "date": normalize_date(f"{day}/{month}/{year}"),
        "movement_type": movement_type,
        "quantity": quantity,
        "unit_cost": unit_value if movement_type == "entrada" else 0,
        "sale_price": unit_value if movement_type == "salida" else 0,
        "total_value": unit_value * quantity,
        "_source_row": source_row,
    }


def _parse_ocr_table_cells(cells, counters, source_row):
    """Parse the standard five-column image table without mixing adjacent numeric fields."""
    if len(cells) != 5:
        return None
    date_match = re.search(
        r"(?<!\d)(\d(?:\s*\d)?)\s*[/-]\s*(\d(?:\s*\d)?)\s*[/-]\s*(20\d{2})(?!\d)",
        cells[0],
    )
    operation_match = re.search(
        r"\b(?:inv(?:entario)?\s*\.?\s*inicial|inventario\s+inicial|compra|venta|entrada|salida|saldo\s+inicial)\b",
        cells[1],
        re.IGNORECASE,
    )
    if not date_match or not operation_match:
        return None

    operation = operation_match.group(0)
    movement_type = _operation_movement_type(operation)
    if movement_type is None:
        return None

    def cell_number(value):
        match = re.search(r"\d[\d.,]*", value)
        if not match:
            return None
        try:
            return parse_number(match.group(0), "Valor")
        except ValueError:
            return None

    quantity = cell_number(cells[2])
    unit_value = cell_number(cells[3])
    total_value = cell_number(cells[4])
    if quantity is None or quantity <= 0:
        quantity = total_value / unit_value if total_value is not None and unit_value else None
    if unit_value is None and quantity and total_value is not None:
        unit_value = total_value / quantity
    if quantity is None or quantity <= 0 or unit_value is None or unit_value < 0:
        return None

    if total_value is not None and unit_value > 0:
        calculated_quantity = total_value / unit_value
        tolerance = max(0.01, abs(total_value) * 1e-6)
        if abs(total_value - quantity * unit_value) > tolerance:
            if abs(calculated_quantity - round(calculated_quantity)) < 1e-6:
                quantity = calculated_quantity

    day, month, year = (re.sub(r"\s+", "", value) for value in date_match.groups())
    try:
        date = datetime.strptime(f"{day}/{month}/{year}", "%d/%m/%Y").strftime("%Y-%m-%d")
    except ValueError:
        return None

    opening = _is_opening_operation(operation)
    if opening:
        description = "SALDO INVENTARIO"
    else:
        counters[movement_type] += 1
        label = "VENTA" if movement_type == "salida" else "COMPRA"
        description = f"{label} {counters[movement_type]}"
    return {
        "sku": "",
        "description": description,
        "date": date,
        "movement_type": movement_type,
        "quantity": quantity,
        "unit_cost": unit_value if movement_type == "entrada" else 0,
        "sale_price": unit_value if movement_type == "salida" else 0,
        "total_value": total_value if total_value is not None else quantity * unit_value,
        "_source_row": source_row,
    }


def _image_table_row_bounds(image):
    """Finds table row separators using dark horizontal borders in a screenshot."""
    width, height = image.size
    grayscale = image.convert("L")
    pixels = grayscale.load()
    separators = []
    for y in range(height):
        dark_pixels = sum(1 for x in range(width) if pixels[x, y] < 200)
        if dark_pixels >= width * 0.55:
            if not separators or y > separators[-1][-1] + 1:
                separators.append([])
            separators[-1].append(y)
    lines = [separator[-1] for separator in separators]
    return [
        (top + 1, bottom)
        for top, bottom in zip(lines, lines[1:])
        if bottom - top >= max(15, height * 0.02)
    ]


def _image_table_column_bounds(image):
    """Finds vertical table separators so OCR can read narrow cells independently."""
    width, height = image.size
    grayscale = image.convert("L")
    pixels = grayscale.load()
    separators = []
    for x in range(width):
        longest_run = run = 0
        for y in range(height):
            if pixels[x, y] < 200:
                run += 1
                longest_run = max(longest_run, run)
            else:
                run = 0
        if longest_run >= height * 0.5:
            if not separators or x > separators[-1][-1] + 1:
                separators.append([])
            separators[-1].append(x)
    lines = [separator[len(separator) // 2] for separator in separators]
    lines = [line for line in lines if 1 < line < width - 2]
    if len(lines) < 2:
        return []
    edges = [0, *lines, width - 1]
    return [
        (left + 2, right - 2)
        for left, right in zip(edges, edges[1:])
        if right - left > 30
    ]


def _read_image_table(image):
    rows = []
    counters = {"entrada": 0, "salida": 0}
    columns = _image_table_column_bounds(image)
    for row_number, (top, bottom) in enumerate(_image_table_row_bounds(image), start=1):
        crop = image.crop((0, top, image.width, bottom))
        crop = crop.resize((crop.width * 4, crop.height * 4))
        text = ""
        for page_mode in (7, 6, 11):
            candidate = pytesseract.image_to_string(crop, lang="spa+eng", config=f"--psm {page_mode}").strip()
            if candidate:
                text = candidate
                break
        record = None
        if columns:
            cell_text = []
            for column_index, (left, right) in enumerate(columns):
                cell = image.crop((left, top, right, bottom))
                cell = cell.resize((cell.width * 5, cell.height * 5))
                config = "--psm 7"
                if column_index == 0:
                    config += " -c tessedit_char_whitelist=0123456789/-"
                elif column_index >= 2:
                    config += " -c tessedit_char_whitelist=0123456789.,Q"
                candidate = pytesseract.image_to_string(
                    cell, lang="spa+eng", config=config
                ).strip()
                cell_text.append(candidate)
            record = _parse_ocr_table_cells(
                cell_text, counters, f"imagen!{row_number}"
            )
        if record is None:
            record = _parse_ocr_table_line(text, counters, f"imagen!{row_number}")
        if record:
            rows.append(record)
    return rows


def _parse_ocr_table_text(text):
    rows = []
    counters = {"entrada": 0, "salida": 0}
    for row_number, line in enumerate(text.splitlines(), start=1):
        record = _parse_ocr_table_line(line, counters, f"imagen!{row_number}")
        if record:
            rows.append(record)
    return rows


def _merge_split_exits(records):
    """Une las filas consecutivas de una misma venta (una por capa consumida) en un solo movimiento."""
    merged = []
    for record in records:
        previous = merged[-1] if merged else None
        if (previous and record["movement_type"] == "salida" and previous["movement_type"] == "salida"
                and record["description"] == previous["description"] and record["date"] == previous["date"]):
            quantity = parse_number(previous["quantity"], "Cantidad") + parse_number(record["quantity"], "Cantidad")
            try:
                total = parse_number(previous.get("total_value"), "Valor") + parse_number(record.get("total_value"), "Valor")
            except ValueError:
                total = None
            previous["quantity"] = quantity
            if total is not None:
                previous["total_value"] = total
                previous["unit_cost"] = total / quantity if quantity else 0
            continue
        merged.append(dict(record))
    return merged


def _is_positive_number(value):
    try:
        return value is not None and parse_number(value, "Cantidad") > 0
    except (TypeError, ValueError):
        return False


def _narrative_unparsed_count(cells, records):
    """Cuenta oraciones con fecha y unidades que el lector de enunciados no logró interpretar."""
    text = " ".join(str(cell) for cell in cells)
    mentioned = len(re.findall(rf"\b\d{{1,2}}\s+de\s+(?:{MONTHS_PATTERN})\b(?:\d[.,]\d|[^.]){{0,160}}?\bunidades?\b", text, re.IGNORECASE))
    parsed = sum(1 for record in records if record.get("description") != "SALDO INVENTARIO")
    return max(mentioned - parsed, 0)


def _parse_narrative_movements(cells, reference_date=""):
    text = " ".join(cells)
    records = []
    opening = re.search(
        rf"saldo\s+(?:de\s+)?inventario\s+(?:de\s+)?{NUMBER_PATTERN}\s+unidades?.{{0,100}}?(?:costo|valor)\s+total\s+(?:de\s+)?(?:Q|GTQ)?\s*{NUMBER_PATTERN}",
        text,
        re.IGNORECASE,
    )
    if opening:
        quantity = parse_number(opening.group(1), "Cantidad inicial")
        total_value = parse_number(opening.group(2), "Valor inicial")
        records.append({"sku": "", "description": "SALDO INVENTARIO", "date": "", "movement_type": "entrada", "quantity": quantity, "unit_cost": total_value / quantity if quantity else 0, "total_value": total_value, "sale_price": 0, "_source_row": "enunciado"})
    months = {"enero": "01", "febrero": "02", "marzo": "03", "abril": "04", "mayo": "05", "junio": "06", "julio": "07", "agosto": "08", "septiembre": "09", "setiembre": "09", "octubre": "10", "noviembre": "11", "diciembre": "12"}
    year_match = re.search(r"\b(20\d{2})\b", text)
    year = year_match.group(1) if year_match else reference_date[:4] if reference_date else str(datetime.now().year)
    operation_pattern = re.compile(
        rf"(?:el\s+)?(\d{{1,2}})\s+de\s+({MONTHS_PATTERN})(?:\s+de\s+(20\d{{2}}))?,?\s+(?:se\s+)?(compraron|compr[oó]|adquirieron|adquiri[oó]|ingresaron|ingres[oó]|vendieron|vendi[oó]|salieron|sali[oó])\s+{NUMBER_PATTERN}\s+unidades?(?:\s+de\s+[^.\d]{{1,40}}?)?\s+(?:a|al|por|con)\s+(?:un\s+|el\s+)?(?:(?:precio|costo|valor)(?:\s+unitario)?\s+de\s+)?(?:Q|GTQ)?\s*\.?\s*{NUMBER_PATTERN}",
        re.IGNORECASE,
    )
    counters = {"entrada": 0, "salida": 0}
    for match in operation_pattern.finditer(text):
        day, month, own_year, action, raw_quantity, raw_price = match.groups()
        movement_type = "salida" if action.lower().startswith(("vend", "sal")) else "entrada"
        counters[movement_type] += 1
        label = "VENTA" if movement_type == "salida" else "COMPRA"
        price = parse_number(raw_price, "Precio")
        records.append({
            "sku": "",
            "description": f"{label} {counters[movement_type]}",
            "date": f"{own_year or year}-{months[month.lower()]}-{int(day):02d}",
            "movement_type": movement_type,
            "quantity": parse_number(raw_quantity, "Cantidad"),
            "unit_cost": price if movement_type == "entrada" else 0,
            "sale_price": price if movement_type == "salida" else 0,
            "total_value": "",
            "_source_row": "enunciado",
        })
    if records and not records[0]["date"]:
        operation_dates = [record["date"] for record in records[1:] if record["date"]]
        records[0]["date"] = min(operation_dates) if operation_dates else reference_date
    return records


def parse_image_with_ocr(file):
    if Image is None or pytesseract is None:
        raise ValueError("Instala Pillow y pytesseract con: py -m pip install -r requirements.txt")
    tesseract_cmd = os.environ.get("TESSERACT_CMD") or shutil.which("tesseract")
    if not tesseract_cmd:
        common_path = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.exists(common_path):
            tesseract_cmd = common_path
    if not tesseract_cmd:
        raise ValueError("Falta instalar Tesseract OCR en Windows. Luego reinicia la aplicación.")
    pytesseract.pytesseract.tesseract_cmd = tesseract_cmd
    try:
        image = Image.open(file.stream)
        image = image.convert("RGB")
        table_rows = _read_image_table(image)
        scaled_image = image.resize((image.width * 3, image.height * 3))
        grayscale = scaled_image.convert("L")
        threshold = grayscale.point(lambda pixel: 255 if pixel > 170 else 0)
        ocr_texts = [
            pytesseract.image_to_string(scaled_image, lang="spa+eng", config="--psm 6"),
            pytesseract.image_to_string(grayscale, lang="spa+eng", config="--psm 11"),
            pytesseract.image_to_string(threshold, lang="spa+eng", config="--psm 6"),
        ]
        text = max(ocr_texts, key=len)
    except pytesseract.TesseractError:
        text = pytesseract.image_to_string(scaled_image)
        ocr_texts = [text]
    if not text.strip():
        raise ValueError("No se encontró texto legible en la imagen.")
    parsed_tables = [_parse_ocr_table_text(ocr_text) for ocr_text in ocr_texts]
    parsed_table = max(parsed_tables, key=len)
    if len(parsed_table) > len(table_rows):
        return parsed_table
    if table_rows:
        return table_rows
    if parsed_table:
        return parsed_table

    def parse_table_row(line):
        match = re.match(r"\s*\d{1,2}[-/]\w{3,9}\s+(?:compra|venta)\b(.*)", line, re.IGNORECASE)
        candidate = match.group(1) if match else line
        values = re.findall(r"\$?\s*[-+]?\d[\d.,]*", candidate)
        if len(values) < 3:
            return None
        quantity, unit_cost, total_value = values[-3:]
        try:
            return {
                "sku": "",
                "description": "Saldo de inventario",
                "quantity": parse_ocr_number(quantity),
                "unit_cost": parse_ocr_number(unit_cost),
                "total_value": parse_ocr_number(total_value),
            }
        except ValueError:
            return None

    def find_value(pattern, default=""):
        match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
        return match.group(1).strip() if match else default

    quantity = find_value(r"(?:cantidad|quantity)\s*[:#-]?\s*([\d.,]+)", "0")
    unit_cost = find_value(r"(?:costo(?:\s+unitario)?|precio(?:\s+unitario)?|unit\s*cost)\s*[:#-]?\s*[Q$]?\s*([\d.,]+)", "0")
    sku = find_value(r"(?:c[oó]digo|sku|codigo)\s*[:#-]?\s*([^\n]+)", "SIN-CODIGO")
    description = find_value(r"(?:descripci[oó]n|producto|art[ií]culo|description)\s*[:#-]?\s*([^\n]+)", "Artículo detectado por OCR")

    def parse_ocr_number(value):
        normalized = value.replace("$", "").replace("Q", "").replace(" ", "")
        if "," in normalized and "." in normalized:
            normalized = normalized.replace(",", "") if normalized.rfind(".") > normalized.rfind(",") else normalized.replace(".", "").replace(",", ".")
        else:
            normalized = normalized.replace(",", ".")
        return float(normalized)

    try:
        table_rows = []
        for ocr_text in ocr_texts:
            table_rows.extend(parse_table_row(line) for line in ocr_text.splitlines())
        table_rows = [row for row in table_rows if row is not None]
        if table_rows:
            return [table_rows[-1]]
        if quantity != "0" or unit_cost != "0":
            return [{"sku": sku, "description": description, "quantity": parse_ocr_number(quantity), "unit_cost": parse_ocr_number(unit_cost)}]
        raise ValueError("No se reconocieron datos numéricos en la tabla de la imagen. Usa una imagen más nítida o recorta solo la tabla.")
    except ValueError as error:
        raise ValueError("El OCR leyó la imagen, pero no pudo convertir cantidad o costo en números.") from error


def build_movements(rows, default_date=None):
    """Convierte las filas leídas de uno o varios archivos en movimientos listos para guardar.

    Devuelve (movimientos, detalles_omitidos, repetidos). Cada movimiento es un dict con:
    sku, description, date (AAAA-MM-DD), type ('entrada'/'salida'), quantity, unit_cost,
    sale_price y source. Las filas sin datos válidos se omiten y se explican en `detalles_omitidos`;
    las operaciones idénticas que aparecen en archivos distintos se cuentan una sola vez.
    """
    default_date = default_date or datetime.now().strftime("%Y-%m-%d")
    movements, skipped, duplicates = [], [], 0
    seen_in_files = {}
    previous_date = ""
    for row in rows:
        where = row.get("_source_row", "?")
        if not any(has_value(value) for value in row.values()):
            continue
        if not has_value(row.get("quantity")):
            skipped.append(f"fila {where}: cantidad vacía")
            continue
        try:
            quantity = parse_number(row.get("quantity"), "Cantidad")
        except ValueError:
            skipped.append(f"fila {where}: cantidad no numérica ({row.get('quantity')})")
            continue
        try:
            if has_value(row.get("unit_cost")):
                unit_cost = parse_number(row.get("unit_cost"), "Costo unitario")
            elif quantity:
                unit_cost = parse_number(row.get("total_value"), "Valor total") / quantity
            else:
                unit_cost = 0.0
            sale_price = parse_number(row.get("sale_price"), "Precio de venta") if has_value(row.get("sale_price")) else 0.0
        except ValueError:
            skipped.append(f"fila {where}: falta un costo o precio numérico (PU / V total)")
            continue
        movement_type = normalize_movement_type(row.get("movement_type"))
        movement_date = normalize_date(row.get("date"))
        source = row.get("_source_file", "")
        key = (movement_date, movement_type, quantity, unit_cost if movement_type == "entrada" else 0)
        if any(other != source for other in seen_in_files.get(key, ())):
            duplicates += 1
            continue
        seen_in_files.setdefault(key, set()).add(source)
        movement_date = movement_date or previous_date or default_date
        previous_date = movement_date
        number = len(movements) + 1
        movements.append({
            "sku": str(row.get("sku") or f"IMP-{number:04d}").strip(),
            "description": str(row.get("description") or f"Sin descripción (fila {number})").strip(),
            "date": movement_date,
            "type": movement_type,
            "quantity": quantity,
            "unit_cost": unit_cost,
            "sale_price": sale_price,
            "source": source,
        })
    return movements, skipped, duplicates
