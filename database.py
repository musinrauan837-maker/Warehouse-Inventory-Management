
import sqlite3
from pathlib import Path
from datetime import datetime

DB_PATH = Path(__file__).parent / "warehouse.db"


def get_connection():
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def initialize_database():
    with get_connection() as connection:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS equipment (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                inventory_number TEXT UNIQUE NOT NULL,
                category TEXT NOT NULL,
                location TEXT NOT NULL,
                quantity INTEGER NOT NULL DEFAULT 0,
                min_quantity INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            )
        """)

        connection.execute("""
            CREATE TABLE IF NOT EXISTS movements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id INTEGER NOT NULL,
                movement_type TEXT NOT NULL,
                quantity INTEGER NOT NULL,
                note TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY (equipment_id)
                REFERENCES equipment(id)
                ON DELETE CASCADE
            )
        """)

        connection.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL
            )
        """)

        user = connection.execute(
            "SELECT id FROM users WHERE username = ?",
            ("admin",)
        ).fetchone()

        if user is None:
            import bcrypt

            password_hash = bcrypt.hashpw(
                b"admin123",
                bcrypt.gensalt()
            ).decode("utf-8")

            connection.execute("""
                INSERT INTO users
                (username, password_hash, role)
                VALUES (?, ?, ?)
            """, ("admin", password_hash, "admin"))

        count = connection.execute(
            "SELECT COUNT(*) AS total FROM equipment"
        ).fetchone()["total"]

        if count == 0:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            demo_items = [
                ("Ноутбук Lenovo", "INV-001", "Компьютеры", "Кабинет 101", 12, 3),
                ("Монитор Samsung", "INV-002", "Мониторы", "Кабинет 102", 8, 2),
                ("Клавиатура Logitech", "INV-003", "Периферия", "Склад A", 25, 5),
                ("Мышь Logitech", "INV-004", "Периферия", "Склад A", 30, 5),
                ("Проектор Epson", "INV-005", "Оборудование", "Аудитория 201", 3, 1),
                ("Принтер HP", "INV-006", "Принтеры", "Кабинет 103", 4, 1),
            ]

            connection.executemany("""
                INSERT INTO equipment
                (name, inventory_number, category, location,
                 quantity, min_quantity, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, [
                (*item, now) for item in demo_items
            ])


def get_all_equipment(search=""):
    with get_connection() as connection:
        return connection.execute("""
            SELECT * FROM equipment
            WHERE name LIKE ?
               OR inventory_number LIKE ?
               OR category LIKE ?
               OR location LIKE ?
            ORDER BY id DESC
        """, (
            f"%{search}%",
            f"%{search}%",
            f"%{search}%",
            f"%{search}%"
        )).fetchall()


def get_equipment_by_id(equipment_id):
    with get_connection() as connection:
        return connection.execute(
            "SELECT * FROM equipment WHERE id = ?",
            (equipment_id,)
        ).fetchone()


def add_equipment(name, inventory_number, category,
                  location, quantity, min_quantity):
    with get_connection() as connection:
        connection.execute("""
            INSERT INTO equipment
            (name, inventory_number, category, location,
             quantity, min_quantity, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            name,
            inventory_number,
            category,
            location,
            quantity,
            min_quantity,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))


def update_equipment(equipment_id, name, inventory_number,
                     category, location, quantity, min_quantity):
    with get_connection() as connection:
        old_item = connection.execute(
            "SELECT quantity FROM equipment WHERE id = ?",
            (equipment_id,)
        ).fetchone()

        if old_item is None:
            raise ValueError("Equipment not found")

        if quantity < 0 or min_quantity < 0:
            raise ValueError("Quantity cannot be negative")

        difference = quantity - old_item["quantity"]

        connection.execute("""
            UPDATE equipment
            SET name = ?,
                inventory_number = ?,
                category = ?,
                location = ?,
                quantity = ?,
                min_quantity = ?
            WHERE id = ?
        """, (
            name,
            inventory_number,
            category,
            location,
            quantity,
            min_quantity,
            equipment_id
        ))

        if difference != 0:
            connection.execute("""
                INSERT INTO movements
                (equipment_id, movement_type, quantity, note, created_at)
                VALUES (?, ?, ?, ?, ?)
            """, (
                equipment_id,
                "IN" if difference > 0 else "OUT",
                abs(difference),
                "Quantity changed during equipment editing",
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ))


def delete_equipment(equipment_id):
    with get_connection() as connection:
        connection.execute(
            "DELETE FROM movements WHERE equipment_id = ?",
            (equipment_id,)
        )
        connection.execute(
            "DELETE FROM equipment WHERE id = ?",
            (equipment_id,)
        )


def make_movement(equipment_id, movement_type, quantity, note=""):
    if quantity <= 0:
        raise ValueError("Quantity must be greater than zero")

    if movement_type not in ("IN", "OUT"):
        raise ValueError("Invalid movement type")

    with get_connection() as connection:
        item = connection.execute(
            "SELECT quantity FROM equipment WHERE id = ?",
            (equipment_id,)
        ).fetchone()

        if item is None:
            raise ValueError("Equipment not found")

        current_quantity = item["quantity"]

        if movement_type == "OUT":
            if current_quantity < quantity:
                raise ValueError("Not enough equipment in stock")
            new_quantity = current_quantity - quantity
        else:
            new_quantity = current_quantity + quantity

        connection.execute(
            "UPDATE equipment SET quantity = ? WHERE id = ?",
            (new_quantity, equipment_id)
        )

        connection.execute("""
            INSERT INTO movements
            (equipment_id, movement_type, quantity, note, created_at)
            VALUES (?, ?, ?, ?, ?)
        """, (
            equipment_id,
            movement_type,
            quantity,
            note,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))


def get_movements():
    with get_connection() as connection:
        return connection.execute("""
            SELECT
                movements.id,
                equipment.name AS equipment_name,
                equipment.inventory_number,
                movements.movement_type,
                movements.quantity,
                movements.note,
                movements.created_at
            FROM movements
            JOIN equipment
            ON equipment.id = movements.equipment_id
            ORDER BY movements.id DESC
        """).fetchall()


def get_statistics():
    with get_connection() as connection:
        total_items = connection.execute(
            "SELECT COUNT(*) AS total FROM equipment"
        ).fetchone()["total"]

        total_quantity = connection.execute(
            "SELECT COALESCE(SUM(quantity), 0) AS total FROM equipment"
        ).fetchone()["total"]

        low_stock = connection.execute("""
            SELECT COUNT(*) AS total
            FROM equipment
            WHERE quantity <= min_quantity
        """).fetchone()["total"]

        movements = connection.execute(
            "SELECT COUNT(*) AS total FROM movements"
        ).fetchone()["total"]

        return {
            "items": total_items,
            "quantity": total_quantity,
            "low_stock": low_stock,
            "movements": movements
        }


def verify_login(username, password):
    import bcrypt

    with get_connection() as connection:
        user = connection.execute(
            "SELECT * FROM users WHERE username = ?",
            (username,)
        ).fetchone()

    if user is None:
        return None

    if bcrypt.checkpw(
        password.encode("utf-8"),
        user["password_hash"].encode("utf-8")
    ):
        return user["role"]

    return None
