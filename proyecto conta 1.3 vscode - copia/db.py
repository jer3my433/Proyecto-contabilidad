"""Acceso a SQLite: conexión, esquema y lectura de movimientos.

`movements` es la única fuente de verdad: cada fila es una entrada (compra o saldo inicial) o una
salida (venta). La valuación se calcula siempre a partir de ella, nunca se guarda.
"""
import os
import sqlite3

from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("STOCKLINE_DB", os.path.join(BASE_DIR, "inventario.db"))

MOVEMENTS_QUERY = (
    "SELECT id, sku, description, movement_date AS date, movement_type AS type, quantity, unit_cost, "
    "COALESCE(sale_price, 0) AS sale_price, source FROM movements ORDER BY movement_date, id"
)

DEMO_USERS = (
    ("admin", "admin123", "admin"),
    ("analista", "analista123", "analyst"),
    ("consulta", "consulta123", "viewer"),
)


def get_db():
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def init_db():
    """Crea las tablas que falten y los usuarios demo. Es seguro llamarla en cada arranque."""
    db = get_db()
    db.executescript(
        """
        CREATE TABLE IF NOT EXISTS users (id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT);
        CREATE TABLE IF NOT EXISTS movements (
            id INTEGER PRIMARY KEY, sku TEXT, description TEXT, movement_date TEXT, movement_type TEXT,
            quantity REAL, unit_cost REAL, source TEXT, created_at TEXT, sale_price REAL DEFAULT 0
        );
        """
    )
    # Bases creadas con versiones anteriores no tenían precio de venta.
    columns = {column[1] for column in db.execute("PRAGMA table_info(movements)")}
    if "sale_price" not in columns:
        db.execute("ALTER TABLE movements ADD COLUMN sale_price REAL DEFAULT 0")
    if not db.execute("SELECT 1 FROM users LIMIT 1").fetchone():
        db.executemany(
            "INSERT INTO users (username, password, role) VALUES (?, ?, ?)",
            [(name, generate_password_hash(password), role) for name, password, role in DEMO_USERS],
        )
    db.commit()
    db.close()


def load_movements(db=None):
    """Movimientos en orden cronológico, listos para `valuation.evaluate_movements`."""
    own_connection = db is None
    db = db or get_db()
    try:
        return [dict(row) for row in db.execute(MOVEMENTS_QUERY).fetchall()]
    finally:
        if own_connection:
            db.close()


def insert_movement(db, movement):
    """Inserta un movimiento (dict con las claves que devuelve `importer.build_movements`)."""
    cursor = db.execute(
        "INSERT INTO movements (sku, description, movement_date, movement_type, quantity, unit_cost, sale_price, source, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, datetime('now', 'localtime'))",
        (movement["sku"], movement["description"], movement["date"], movement["type"], movement["quantity"],
         movement["unit_cost"], movement.get("sale_price", 0.0), movement["source"]),
    )
    return cursor.lastrowid
