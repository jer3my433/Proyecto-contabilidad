from copy import deepcopy


METHOD_LABELS = {
    "fifo": "FIFO / PEPS",
    "lifo": "LIFO / UEPS",
    "average": "Promedio ponderado",
}


def _number(value):
    return float(value or 0)


OUTGOING_WORDS = {"salida", "salidas", "venta", "ventas", "out", "issue"}


def normalize_movement_type(value):
    """'salida' para ventas/salidas; cualquier otro valor (o vacío) es una 'entrada'."""
    text = str(value or "entrada").strip().lower()
    return "salida" if text in OUTGOING_WORDS else "entrada"


def _is_opening(description, kardex_is_empty, movement_type):
    """El 'saldo de inventario' inicial se trata como inventario inicial, no como compra."""
    text = str(description or "").strip().lower()
    return kardex_is_empty and movement_type == "entrada" and text.startswith("saldo")


def _excess_error(index, description, date, requested, available):
    when = f", {date}" if date else ""
    return ValueError(
        f"Movimiento {index} ({description}{when}): la salida de {requested:g} unidades excede las unidades disponibles ({available:g})."
    )


def _layer_text(layers):
    return "; ".join(f"{layer['quantity']:.2f} x Q {layer['unit_cost']:.2f} = Q {layer['value']:.2f}" for layer in layers)


def evaluate_movements(movements, method):
    if method not in {"fifo", "lifo", "average"}:
        raise ValueError("Método de valuación no válido.")
    layers = []
    kardex = []
    next_layer_id = 1
    total_purchases = total_sales = units_purchased = units_sold = 0.0
    initial_quantity = initial_value = 0.0
    sales_value = 0.0
    has_sale_prices = False
    for index, raw in enumerate(movements, start=1):
        quantity = _number(raw.get("quantity"))
        unit_cost = _number(raw.get("unit_cost"))
        if quantity < 0 or unit_cost < 0:
            raise ValueError(f"Movimiento {index}: no se permiten cantidades ni costos negativos.")
        movement_type = normalize_movement_type(raw.get("type"))
        if quantity == 0:
            continue
        date = str(raw.get("date") or "")
        description = str(raw.get("description") or "Movimiento")
        sale_price = _number(raw.get("sale_price"))
        opening = _is_opening(description, not kardex, movement_type)
        entry_value = quantity * unit_cost if movement_type == "entrada" else 0.0
        exit_value = 0.0
        consumed = []
        if movement_type == "entrada":
            if method == "average":
                combined_quantity = sum(layer["quantity"] for layer in layers) + quantity
                combined_value = sum(layer["value"] for layer in layers) + entry_value
                layers[:] = [{
                    "id": next_layer_id,
                    "quantity": combined_quantity,
                    "unit_cost": combined_value / combined_quantity,
                    "value": combined_value,
                    "date": date,
                }]
            else:
                layers.append({"id": next_layer_id, "quantity": quantity, "unit_cost": unit_cost, "value": entry_value, "date": date})
            next_layer_id += 1
            if opening:
                initial_quantity += quantity
                initial_value += entry_value
            else:
                units_purchased += quantity
                total_purchases += entry_value
        else:
            remaining = quantity
            if method == "average":
                available_value = sum(layer["value"] for layer in layers)
                available_quantity = sum(layer["quantity"] for layer in layers)
                if remaining > available_quantity + 1e-9:
                    raise _excess_error(index, description, date, remaining, available_quantity)
                average_cost = available_value / available_quantity if available_quantity else 0
                exit_value = remaining * average_cost
                consumed = [{"layer_id": layers[0]["id"] if layers else 0, "quantity": remaining, "unit_cost": average_cost, "value": exit_value}]
                remaining_quantity = max(available_quantity - remaining, 0.0)
                remaining_value = max(available_value - exit_value, 0.0)
                layers[:] = [{
                    "id": next_layer_id,
                    "quantity": remaining_quantity,
                    "unit_cost": remaining_value / remaining_quantity if remaining_quantity else 0.0,
                    "value": remaining_value,
                    "date": date,
                }] if remaining_quantity > 1e-9 else []
                consumed[0]["remaining_quantity"] = remaining_quantity
                consumed[0]["remaining_value"] = remaining_value
                next_layer_id += 1
            else:
                available_quantity = sum(layer["quantity"] for layer in layers)
                if remaining > available_quantity + 1e-9:
                    raise _excess_error(index, description, date, remaining, available_quantity)
                while remaining > 1e-9:
                    layer_index = 0 if method == "fifo" else -1
                    layer = layers[layer_index]
                    take = min(remaining, layer["quantity"])
                    value = take * layer["unit_cost"]
                    exit_value += value
                    layer["quantity"] -= take
                    layer["value"] = layer["quantity"] * layer["unit_cost"]
                    consumed.append({
                        "layer_id": layer["id"], "quantity": take, "unit_cost": layer["unit_cost"], "value": value,
                        "remaining_quantity": max(layer["quantity"], 0.0), "remaining_value": max(layer["value"], 0.0),
                    })
                    remaining -= take
                    if layer["quantity"] <= 1e-9:
                        layers.pop(layer_index)
            units_sold += quantity
            total_sales += exit_value
            if sale_price > 0:
                has_sale_prices = True
                sales_value += quantity * sale_price
        current_quantity = sum(layer["quantity"] for layer in layers)
        current_value = sum(layer["value"] for layer in layers)
        kardex.append({
            "line": index,
            "date": date,
            "type": movement_type,
            "description": description,
            "entry_quantity": quantity if movement_type == "entrada" else 0.0,
            "entry_unit_cost": unit_cost if movement_type == "entrada" else 0.0,
            "entry_value": entry_value,
            "exit_quantity": quantity if movement_type == "salida" else 0.0,
            "exit_unit_cost": exit_value / quantity if movement_type == "salida" else 0.0,
            "exit_value": exit_value,
            "balance_quantity": current_quantity,
            "balance_value": current_value,
            "consumed_layers": _layer_text(consumed),
            "consumed_detail": consumed,
            "balance_layers": deepcopy(layers),
            "is_opening": opening,
            "sale_price": sale_price if movement_type == "salida" else 0.0,
            "sale_value": quantity * sale_price if movement_type == "salida" else 0.0,
        })
    final_quantity = sum(layer["quantity"] for layer in layers)
    final_value = sum(layer["value"] for layer in layers)
    available_quantity = initial_quantity + units_purchased
    available_value = initial_value + total_purchases
    validation_difference = final_value - (available_value - total_sales)
    validations = {
        "movements_processed": len(kardex),
        "quantities_non_negative": all(row["entry_quantity"] >= 0 and row["exit_quantity"] >= 0 for row in kardex),
        "layers_consistent": final_quantity >= -1e-9 and final_value >= -1e-9,
        "equation_balances": abs(validation_difference) < 0.01,
        "difference": validation_difference,
    }
    summary = {
        "initial_quantity": initial_quantity,
        "initial_value": initial_value,
        "purchases_quantity": units_purchased,
        "purchases_value": total_purchases,
        "available_quantity": available_quantity,
        "available_value": available_value,
        "sold_quantity": units_sold,
        "cost_of_sales": total_sales,
        "final_quantity": final_quantity,
        "final_unit_cost": final_value / final_quantity if final_quantity else 0.0,
        "final_value": final_value,
        "equation_difference": validation_difference,
        "sales_value": sales_value if has_sale_prices else None,
        "gross_margin": sales_value - total_sales if has_sale_prices else None,
    }
    return {"method": method, "method_label": METHOD_LABELS[method], "kardex": kardex, "layers": deepcopy(layers), "summary": summary, "validations": validations}


def compare_methods(movements):
    return [evaluate_movements(movements, method) for method in ("fifo", "lifo", "average")]
