"""Stockline: valuación de inventarios (PEPS, UEPS y promedio ponderado) en quetzales.

Este archivo solo contiene la aplicación web (rutas, sesión y permisos). La lógica vive en:
  valuation.py    cálculo de los métodos de valuación
  importer.py     lectura de Excel, CSV, PDF e imágenes
  excel_export.py exportación a Excel con el diseño del Excel de referencia
  pdf_export.py   exportación a PDF
  db.py           base de datos SQLite
"""
import csv
import hmac
import io
import os
import secrets
import sqlite3
from datetime import datetime
from functools import wraps
from zipfile import BadZipFile

from flask import Flask, abort, flash, jsonify, redirect, render_template, request, send_file, session, url_for
from werkzeug.security import check_password_hash

import db as database
from db import get_db, init_db, insert_movement, load_movements
from excel_export import build_kardex_workbook, kardex_rows
from importer import available_excel_sheets, build_movements, normalize_date, parse_number, parse_upload
from pdf_export import build_kardex_pdf
from valuation import compare_methods, evaluate_movements

EXCEL_MIMETYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EDIT_ROLES = ("admin", "analyst")
UPLOAD_ERRORS = (ValueError, UnicodeDecodeError, csv.Error, AttributeError, ImportError, OSError, TypeError, BadZipFile)
DASHBOARD_SECTIONS = ("resumen", "inventario", "importar", "manual", "reportes")


def _secret_key():
    """Clave de sesión: la variable SECRET_KEY o, si no existe, una clave aleatoria guardada en .secret_key."""
    key = os.environ.get("SECRET_KEY")
    if key:
        return key
    path = os.path.join(database.BASE_DIR, ".secret_key")
    try:
        with open(path, encoding="utf8") as handle:
            return handle.read().strip()
    except FileNotFoundError:
        key = secrets.token_hex(32)
        with open(path, "w", encoding="utf8") as handle:
            handle.write(key)
        return key


app = Flask(__name__)
app.config.update(SECRET_KEY=_secret_key(), SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax", MAX_CONTENT_LENGTH=25 * 1024 * 1024)


# --------------------------------------------------------------------------- seguridad

def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(16)
    return session["csrf"]


app.jinja_env.globals["csrf_token"] = csrf_token


@app.before_request
def verify_csrf():
    if request.method in {"POST", "PUT", "PATCH", "DELETE"}:
        sent = request.form.get("csrf_token") or request.headers.get("X-CSRF-Token", "")
        if not sent or not hmac.compare_digest(sent, session.get("csrf", "")):
            abort(400, "La sesión caducó o el formulario no es válido. Recarga la página e inténtalo de nuevo.")


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped


def role_required(*roles):
    def decorator(view):
        @wraps(view)
        def wrapped(*args, **kwargs):
            if session.get("role") not in roles:
                flash("Tu rol no tiene permiso para realizar esta acción.", "error")
                return redirect(url_for("dashboard"))
            return view(*args, **kwargs)
        return wrapped
    return decorator


# --------------------------------------------------------------------------- sesión

@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        db = get_db()
        user = db.execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
        db.close()
        if user and check_password_hash(user["password"], request.form.get("password", "")):
            token = session.get("csrf")
            session.clear()
            session.update(user_id=user["id"], username=user["username"], role=user["role"], csrf=token or secrets.token_hex(16))
            return redirect(url_for("dashboard"))
        flash("Usuario o clave incorrectos.", "error")
    return render_template("login.html")


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# --------------------------------------------------------------------------- panel

def _valuations(movements):
    """(resultados de los tres métodos, mensaje de error). Con datos inválidos devuelve ([], error)."""
    try:
        return compare_methods(movements), None
    except ValueError as error:
        return [], str(error)


@app.get("/dashboard")
@app.get("/dashboard/<section>")
@login_required
def dashboard(section="resumen"):
    if section not in DASHBOARD_SECTIONS:
        return redirect(url_for("dashboard", section="resumen"))
    movements = load_movements()
    results, valuation_error = _valuations(movements)
    fractional_quantities = any(
        abs(row[key] - round(row[key])) > 1e-9
        for result in results
        for row in result["kardex"]
        for key in ("entry_quantity", "exit_quantity")
    )
    for result in results:
        result["display_kardex"] = [
            row
            for movement in result["kardex"]
            for row in kardex_rows(movement, result["method"])
        ]
    return render_template(
        "dashboard.html", movements=movements, results=results, valuation_error=valuation_error, active_section=section,
        fractional_quantities=fractional_quantities,
        today=datetime.now().strftime("%d/%m/%Y"), today_iso=datetime.now().strftime("%Y-%m-%d"),
    )


@app.get("/api/summary")
@login_required
def summary():
    movements = load_movements()
    results, error = _valuations(movements)
    return jsonify({
        "movements": len(movements),
        "error": error,
        "methods": {r["method"]: {"final_quantity": r["summary"]["final_quantity"], "final_value": r["summary"]["final_value"],
                                  "cost_of_sales": r["summary"]["cost_of_sales"]} for r in results},
    })


@app.post("/reset-evaluations")
@login_required
@role_required(*EDIT_ROLES)
def reset_evaluations():
    db = get_db()
    db.execute("DELETE FROM movements")
    db.commit()
    db.close()
    flash("Se borraron todos los movimientos. Ya puedes importar un archivo nuevo.", "success")
    return redirect(url_for("dashboard", section="resumen"))


# --------------------------------------------------------------------------- movimientos

def _save_if_valid(apply_change, success_message, section):
    """Aplica un cambio y lo confirma solo si el inventario sigue siendo coherente (sin salidas mayores a las existencias)."""
    db = get_db()
    try:
        apply_change(db)
        compare_methods(load_movements(db))
    except ValueError as error:
        db.rollback()
        flash(f"No se guardó el cambio: {error}", "error")
    else:
        db.commit()
        flash(success_message, "success")
    finally:
        db.close()
    return redirect(url_for("dashboard", section=section))


def _read_upload_rows(uploaded_files, sheet_name=None):
    rows, file_errors = [], []
    for uploaded in uploaded_files:
        try:
            file_rows = parse_upload(uploaded, sheet_name=sheet_name)
        except UPLOAD_ERRORS as error:
            file_errors.append(f"{uploaded.filename}: {error}")
            continue
        for row in file_rows:
            row["_source_file"] = uploaded.filename
        rows.extend(file_rows)
    return rows, file_errors


@app.post("/upload/sheets")
@login_required
@role_required(*EDIT_ROLES)
def upload_sheets():
    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename:
        return jsonify(error="Selecciona un archivo Excel."), 400
    try:
        sheets = available_excel_sheets(uploaded)
    except UPLOAD_ERRORS as error:
        return jsonify(error=str(error)), 400
    return jsonify(sheets=sheets)


@app.post("/upload")
@login_required
@role_required(*EDIT_ROLES)
def upload():
    uploaded_files = [item for item in request.files.getlist("file") if item and item.filename]
    if not uploaded_files:
        flash("Selecciona uno o varios archivos para importar.", "error")
        return redirect(url_for("dashboard", section="importar"))
    sheet_name = request.form.get("worksheet", "").strip() or None
    rows, file_errors = _read_upload_rows(uploaded_files, sheet_name)
    if not rows:
        flash("; ".join(file_errors[:5]) or "No se encontraron operaciones legibles en los archivos seleccionados.", "error")
        return redirect(url_for("dashboard", section="importar"))
    movements, skipped, duplicates = build_movements(rows)
    if not movements:
        flash("No se encontraron filas con datos. Revisa que haya encabezados y que Cantidad tenga valores.", "error")
        return redirect(url_for("dashboard", section="importar"))

    db = get_db()
    try:
        existing = db.execute("SELECT COUNT(*) FROM movements").fetchone()[0]
        for movement in movements:
            insert_movement(db, movement)
        compare_methods(load_movements(db))
        db.commit()
    except ValueError as error:
        db.rollback()
        flash(f"No se importó nada porque la valuación no cuadra: {error}", "error")
        return redirect(url_for("dashboard", section="importar"))
    except (sqlite3.Error, KeyError, TypeError):
        db.rollback()
        app.logger.exception("Error al guardar los movimientos importados")
        flash("No se pudo guardar el archivo. Verifica su formato y sus columnas.", "error")
        return redirect(url_for("dashboard", section="importar"))
    finally:
        db.close()

    message = f"{len(movements)} movimientos importados desde {len(uploaded_files) - len(file_errors)} archivo(s)."
    if existing:
        message += (f" Atención: ya había {existing} movimientos guardados y estos se agregaron a ellos, por lo que la valuación "
                    "combina ambas cargas. Si quieres valuar solo este archivo, limpia las evaluaciones antes de importar.")
    if duplicates:
        message += f" Se omitieron {duplicates} operaciones repetidas entre archivos."
    if file_errors:
        message += " No se pudieron leer: " + "; ".join(file_errors[:3]) + "."
    if skipped:
        message += f" Se omitieron {len(skipped)} filas sin datos válidos: " + "; ".join(skipped[:10]) + "."
    flash(message, "success")
    return redirect(url_for("dashboard", section="resumen"))


def _read_movement_form():
    """Lee y valida los campos de un movimiento enviados desde un formulario."""
    kind = "salida" if request.form.get("type") == "salida" else "entrada"
    quantity = parse_number(request.form.get("quantity"), "Cantidad")
    amount = parse_number(request.form.get("amount") or "0", "Costo o precio")
    if quantity <= 0:
        raise ValueError("La cantidad debe ser mayor que cero.")
    if amount < 0:
        raise ValueError("El costo o precio no puede ser negativo.")
    date = normalize_date(request.form.get("date")) or datetime.now().strftime("%Y-%m-%d")
    return {
        "description": request.form.get("description", "").strip() or ("Venta" if kind == "salida" else "Compra"),
        "date": date, "type": kind, "quantity": quantity,
        "unit_cost": amount if kind == "entrada" else 0.0,
        "sale_price": amount if kind == "salida" else 0.0,
    }


@app.post("/movements/manual")
@login_required
@role_required(*EDIT_ROLES)
def manual_movement():
    try:
        movement = _read_movement_form()
    except ValueError as error:
        flash(str(error), "error")
        return redirect(url_for("dashboard", section="manual"))
    movement.update(sku=request.form.get("sku", "").strip() or "MANUAL", source="Carga manual")
    return _save_if_valid(lambda db: insert_movement(db, movement), "Movimiento agregado.", "inventario")


@app.post("/movements/<int:movement_id>")
@login_required
@role_required(*EDIT_ROLES)
def update_movement(movement_id):
    try:
        movement = _read_movement_form()
    except ValueError as error:
        flash(str(error), "error")
        return redirect(url_for("dashboard", section="inventario"))

    def apply(db):
        updated = db.execute(
            "UPDATE movements SET description = ?, movement_date = ?, movement_type = ?, quantity = ?, unit_cost = ?, sale_price = ? WHERE id = ?",
            (movement["description"], movement["date"], movement["type"], movement["quantity"], movement["unit_cost"],
             movement["sale_price"], movement_id),
        ).rowcount
        if not updated:
            raise ValueError("El movimiento ya no existe.")

    return _save_if_valid(apply, "Movimiento actualizado.", "inventario")


@app.post("/movements/<int:movement_id>/delete")
@login_required
@role_required(*EDIT_ROLES)
def delete_movement(movement_id):
    return _save_if_valid(lambda db: db.execute("DELETE FROM movements WHERE id = ?", (movement_id,)),
                          "Movimiento eliminado.", "inventario")


# --------------------------------------------------------------------------- valuación y reportes

def _download_name(method):
    return f"kardex_{method}" if method != "comparison" else "valuacion_inventarios"


@app.get("/valuation/comparison")
@login_required
def valuation_comparison():
    results, error = _valuations(load_movements())
    return render_template("comparison.html", results=results, error=error)


@app.get("/valuation/comparison/<report_format>")
@login_required
def valuation_comparison_report(report_format):
    results, error = _valuations(load_movements())
    if error:
        flash(error, "error")
        return redirect(url_for("valuation_comparison"))
    return _send_report(results, report_format, "comparison", fallback=url_for("valuation_comparison"))


@app.get("/valuation/<method>")
@login_required
def valuation_detail(method):
    result = error = None
    try:
        result = evaluate_movements(load_movements(), method)
    except ValueError as exception:
        error = str(exception)
    return render_template("valuation.html", result=result, error=error)


@app.get("/valuation/<method>/<report_format>")
@login_required
def valuation_report(method, report_format):
    try:
        result = evaluate_movements(load_movements(), method)
    except ValueError as exception:
        flash(str(exception), "error")
        return redirect(url_for("valuation_detail", method=method))
    return _send_report([result], report_format, method, fallback=url_for("valuation_detail", method=method))


def _send_report(results, report_format, name, fallback):
    if report_format == "excel":
        output = io.BytesIO()
        build_kardex_workbook(results).save(output)
        output.seek(0)
        return send_file(output, as_attachment=True, download_name=f"{_download_name(name)}.xlsx", mimetype=EXCEL_MIMETYPE)
    if report_format == "pdf":
        return send_file(build_kardex_pdf(results), as_attachment=True, download_name=f"{_download_name(name)}.pdf", mimetype="application/pdf")
    flash("Formato de reporte no disponible.", "error")
    return redirect(fallback)


@app.get("/report/<report_format>")
@login_required
def report(report_format):
    """Enlace de siempre del panel: ahora descarga la valuación de los tres métodos."""
    return redirect(url_for("valuation_comparison_report", report_format=report_format))


init_db()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5000)), debug=os.environ.get("STOCKLINE_DEBUG") == "1")
