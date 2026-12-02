import sqlite3
import pytest
import app as warehouse_app


@pytest.fixture
def db(tmp_path, monkeypatch):
    test_db = tmp_path / "test_database.db"

    monkeypatch.setattr(warehouse_app, "DB_PATH", str(test_db))
    warehouse_app.init_db()

    connection = warehouse_app.get_db()

    yield connection

    connection.close()


def insert_test_equipment(db):
    cursor = db.execute("""
        INSERT INTO equipment
        (name, category, quantity, min_quantity, unit, location, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        "Database Test Laptop",
        "Electronics",
        15,
        3,
        "pcs",
        "Room 101",
        "2026-12-02 12:00:00"
    ))

    db.commit()
    return cursor.lastrowid


def test_database_connection(db):
    result = db.execute("SELECT 1").fetchone()

    assert result[0] == 1


def test_insert_and_read_equipment(db):
    item_id = insert_test_equipment(db)

    item = db.execute(
        "SELECT * FROM equipment WHERE id = ?",
        (item_id,)
    ).fetchone()

    assert item is not None
    assert item["name"] == "Database Test Laptop"
    assert item["quantity"] == 15


def test_update_equipment(db):
    item_id = insert_test_equipment(db)

    db.execute("""
        UPDATE equipment
        SET quantity = ?
        WHERE id = ?
    """, (25, item_id))

    db.commit()

    item = db.execute(
        "SELECT quantity FROM equipment WHERE id = ?",
        (item_id,)
    ).fetchone()

    assert item["quantity"] == 25


def test_delete_equipment(db):
    item_id = insert_test_equipment(db)

    db.execute(
        "DELETE FROM equipment WHERE id = ?",
        (item_id,)
    )

    db.commit()

    item = db.execute(
        "SELECT * FROM equipment WHERE id = ?",
        (item_id,)
    ).fetchone()

    assert item is None


def test_transaction_rollback(db):
    db.execute("BEGIN")

    cursor = db.execute("""
        INSERT INTO equipment
        (name, category, quantity, min_quantity, unit, location, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        "Rollback Test",
        "Test",
        10,
        2,
        "pcs",
        "Room 202",
        "2026-12-02 12:00:00"
    ))

    item_id = cursor.lastrowid

    db.rollback()

    item = db.execute(
        "SELECT * FROM equipment WHERE id = ?",
        (item_id,)
    ).fetchone()

    assert item is None


def test_database_integrity(db):
    result = db.execute("PRAGMA integrity_check").fetchone()

    assert result[0] == "ok"


def test_foreign_key_integrity(db):
    result = db.execute("PRAGMA foreign_key_check").fetchall()

    assert result == []
