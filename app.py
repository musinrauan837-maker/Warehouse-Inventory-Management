
import os
import sqlite3
from functools import wraps
from datetime import datetime, timedelta
from io import BytesIO
from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, send_file, jsonify
)
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


app = Flask(__name__)
app.secret_key = os.environ.get(
    "SECRET_KEY",
    "warehouse-project-change-this-key"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "warehouse_web.db")


# --------------------------------------------------
# DATABASE
# --------------------------------------------------

def get_db():
    connection = sqlite3.connect(
        DB_PATH,
        timeout=30
    )
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection



def init_db():
    db = get_db()

    try:
        # Enable WAL mode
        db.execute("PRAGMA journal_mode = WAL")

        # USERS TABLE
        db.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL
            )
        """)

        user_columns = [
            row["name"]
            for row in db.execute(
                "PRAGMA table_info(users)"
            ).fetchall()
        ]

        if "role" not in user_columns:
            db.execute("""
                ALTER TABLE users
                ADD COLUMN role TEXT NOT NULL DEFAULT 'user'
            """)

        # EQUIPMENT TABLE
        db.execute("""
            CREATE TABLE IF NOT EXISTS equipment (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                category TEXT DEFAULT '',
                quantity INTEGER NOT NULL DEFAULT 0,
                min_quantity INTEGER NOT NULL DEFAULT 5,
                unit TEXT DEFAULT 'pcs',
                location TEXT DEFAULT '',
                created_at TEXT NOT NULL DEFAULT ''
            )
        """)

        equipment_columns = [
            row["name"]
            for row in db.execute(
                "PRAGMA table_info(equipment)"
            ).fetchall()
        ]

        equipment_migrations = {
            "category": "TEXT DEFAULT ''",
            "quantity": "INTEGER NOT NULL DEFAULT 0",
            "min_quantity": "INTEGER NOT NULL DEFAULT 5",
            "unit": "TEXT DEFAULT 'pcs'",
            "location": "TEXT DEFAULT ''",
            "created_at": "TEXT NOT NULL DEFAULT ''"
        }

        for column, definition in equipment_migrations.items():
            if column not in equipment_columns:
                db.execute(
                    f"ALTER TABLE equipment ADD COLUMN {column} {definition}"
                )

        # MOVEMENTS TABLE
        db.execute("""
            CREATE TABLE IF NOT EXISTS movements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                equipment_id INTEGER,
                equipment_name TEXT NOT NULL,
                movement_type TEXT NOT NULL,
                quantity INTEGER NOT NULL,
                note TEXT DEFAULT '',
                username TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                FOREIGN KEY (equipment_id) REFERENCES equipment(id)
                    ON DELETE SET NULL
            )
        """)

        # MOVEMENTS MIGRATION
        movement_columns = [
            row["name"]
            for row in db.execute(
                "PRAGMA table_info(movements)"
            ).fetchall()
        ]

        if "username" not in movement_columns:
            db.execute("""
                ALTER TABLE movements
                ADD COLUMN username TEXT DEFAULT ''
            """)

        # ACCOUNTS
        accounts = [
            ("admin", generate_password_hash("admin123"), "admin"),
            ("user", generate_password_hash("user123"), "user")
        ]

        for username, password, role in accounts:
            db.execute("""
                INSERT OR IGNORE INTO users (username, password, role)
                VALUES (?, ?, ?)
            """, (username, password, role))

        # Ensure admin role
        db.execute("""
            UPDATE users
            SET role = 'admin'
            WHERE username = 'admin'
        """)

        # DEMO DATA
        count = db.execute(
            "SELECT COUNT(*) FROM equipment"
        ).fetchone()[0]

        if count == 0:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            demo_items = [
                ("Laptop Lenovo", "Electronics", 15, 5, "pcs", "Room 101", now),
                ("Office Chair", "Furniture", 24, 5, "pcs", "Room 102", now),
                ("Projector Epson", "Electronics", 4, 2, "pcs", "Room 201", now),
                ("Printer HP", "Electronics", 3, 5, "pcs", "Room 103", now),
                ("Whiteboard", "Furniture", 10, 3, "pcs", "Room 202", now)
            ]

            db.executemany("""
                INSERT INTO equipment
                (name, category, quantity, min_quantity, unit, location, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, demo_items)

        db.commit()

    except sqlite3.Error:
        db.rollback()
        raise

    finally:
        db.close()



# --------------------------------------------------
# LANGUAGE
# --------------------------------------------------

TRANSLATIONS = {
    "ru": {
        "dashboard": "Панель управления",
        "equipment": "Оборудование",
        "history": "История операций",
        "logout": "Выйти",
        "admin": "Администратор",
        "user": "Пользователь",
        "total_items": "Всего позиций",
        "total_quantity": "Всего единиц",
        "low_stock": "Мало на складе",
        "categories": "Категории",
        "equipment_list": "Список оборудования",
        "add_equipment": "Добавить оборудование",
        "name": "Название",
        "category": "Категория",
        "quantity": "Количество",
        "min_quantity": "Минимальный запас",
        "unit": "Единица",
        "location": "Местоположение",
        "actions": "Действия",
        "search": "Поиск оборудования...",
        "edit": "Изменить",
        "delete": "Удалить",
        "save": "Сохранить",
        "cancel": "Отмена",
        "print": "Печать",
        "export": "Экспорт Excel",
        "movement": "Складская операция",
        "incoming": "Поступление",
        "outgoing": "Выдача",
        "note": "Комментарий",
        "submit": "Подтвердить",
        "date": "Дата",
        "type": "Тип операции",
        "performed_by": "Кто выполнил",
        "no_data": "Нет данных",
        "login": "Вход в систему",
        "username": "Логин",
        "password": "Пароль",
        "sign_in": "Войти",
        "welcome": "Добро пожаловать",
        "login_error": "Неверный логин или пароль",
        "forbidden": "У вас недостаточно прав для этого действия.",
        "saved": "Изменения сохранены.",
        "deleted": "Запись удалена.",
        "movement_saved": "Операция успешно выполнена.",
        "not_enough": "Недостаточно товара на складе.",
        "required": "Заполните обязательные поля.",
        "confirm_delete": "Вы уверены, что хотите удалить эту запись?",
        "recent_activity": "Последние операции",
        "stock_status": "Состояние запасов",
        "in_stock": "В наличии",
"low_stock_status": "Мало запасов",
"out_of_stock": "Нет в наличии",
"stock_quantity": "Количество товаров",
"stock_distribution": "Распределение запасов",
"movement_analysis": "Анализ движения товаров",
        "all": "Все",
        "print_report": "Отчёт по складу"
    },

    "kz": {
        "dashboard": "Басқару тақтасы",
        "equipment": "Жабдықтар",
        "history": "Операциялар тарихы",
        "logout": "Шығу",
        "admin": "Әкімші",
        "user": "Пайдаланушы",
        "total_items": "Позициялар саны",
        "total_quantity": "Жалпы саны",
        "low_stock": "Қоры аз",
        "categories": "Санаттар",
        "equipment_list": "Жабдықтар тізімі",
        "add_equipment": "Жабдық қосу",
        "name": "Атауы",
        "category": "Санат",
        "quantity": "Саны",
        "min_quantity": "Ең аз қор",
        "unit": "Өлшем бірлігі",
        "location": "Орналасқан жері",
        "actions": "Әрекеттер",
        "search": "Жабдықты іздеу...",
        "edit": "Өзгерту",
        "delete": "Жою",
        "save": "Сақтау",
        "cancel": "Болдырмау",
        "print": "Басып шығару",
        "export": "Excel экспорты",
        "movement": "Қойма операциясы",
        "incoming": "Кіріс",
        "outgoing": "Шығыс",
        "note": "Түсініктеме",
        "submit": "Растау",
        "date": "Күні",
        "type": "Операция түрі",
        "performed_by": "Орындаған",
        "no_data": "Деректер жоқ",
        "login": "Жүйеге кіру",
        "username": "Логин",
        "password": "Құпия сөз",
        "sign_in": "Кіру",
        "welcome": "Қош келдіңіз",
        "login_error": "Логин немесе құпия сөз қате",
        "forbidden": "Бұл әрекетті орындауға құқығыңыз жоқ.",
        "saved": "Өзгерістер сақталды.",
        "deleted": "Жазба жойылды.",
        "movement_saved": "Операция сәтті орындалды.",
        "not_enough": "Қоймада тауар жеткіліксіз.",
        "required": "Міндетті өрістерді толтырыңыз.",
        "confirm_delete": "Бұл жазбаны жойғыңыз келетініне сенімдісіз бе?",
        "recent_activity": "Соңғы операциялар",
        "stock_status": "Қор жағдайы",
        "in_stock": "Қоймада бар",
"low_stock_status": "Қор аз",
"out_of_stock": "Қоймада жоқ",
"stock_quantity": "Тауарлар саны",
"stock_distribution": "Қордың бөлінуі",
"movement_analysis": "Тауар қозғалысын талдау",
        "all": "Барлығы",
        "print_report": "Қойма есебі"
    }
}


@app.before_request
def set_default_language():
    if "lang" not in session:
        session["lang"] = "ru"


@app.context_processor
def inject_common_values():
    lang = session.get("lang", "ru")

    return {
        "t": TRANSLATIONS.get(lang, TRANSLATIONS["ru"]),
        "current_lang": lang,
        "current_user": session.get("username"),
        "current_role": session.get("role"),
        "is_admin": session.get("role") == "admin"
    }


def tr(key):
    lang = session.get("lang", "ru")
    return TRANSLATIONS.get(lang, TRANSLATIONS["ru"]).get(key, key)


# --------------------------------------------------
# ACCESS CONTROL
# --------------------------------------------------

def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))

        return view(*args, **kwargs)

    return wrapped


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))

        if session.get("role") != "admin":
            flash(tr("forbidden"), "danger")
            return redirect(url_for("dashboard"))

        return view(*args, **kwargs)

    return wrapped


# --------------------------------------------------
# AUTHENTICATION
# --------------------------------------------------

@app.route("/login", methods=["GET", "POST"])
def login():

    if session.get("user_id"):
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        db = get_db()

        try:
            account = db.execute(
                "SELECT * FROM users WHERE username = ?",
                (username,)
            ).fetchone()
        finally:
            db.close()

        if account and check_password_hash(account["password"], password):
            session.clear()
            session["user_id"] = account["id"]
            session["username"] = account["username"]
            session["role"] = account["role"]
            session["lang"] = request.form.get("lang", "ru")

            return redirect(url_for("dashboard"))

        flash(tr("login_error"), "danger")

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/change-language/<lang>")
def change_language(lang):
    if lang not in ("ru", "kz"):
        lang = "ru"

    session["lang"] = lang

    return redirect(request.referrer or url_for("dashboard"))



# --------------------------------------------------
# DASHBOARD
# --------------------------------------------------

@app.route("/")
@login_required
def dashboard():
    db = get_db()

    try:
        # Все товары
        equipment = db.execute("""
            SELECT * FROM equipment
            ORDER BY id DESC
        """).fetchall()

        # Общая статистика
        total_items = len(equipment)

        total_quantity = sum(
            item["quantity"] for item in equipment
        )

        # Товары с низким запасом
        low_stock_items = [
            item for item in equipment
            if item["quantity"] <= item["min_quantity"]
        ]

        low_stock = len(low_stock_items)

        # Товары, которых нет в наличии
        out_of_stock = sum(
            1 for item in equipment
            if item["quantity"] <= 0
        )

        # Товары с нормальным запасом
        normal_stock = sum(
            1 for item in equipment
            if item["quantity"] > item["min_quantity"]
        )

        # Количество категорий
        categories_count = len(set(
            item["category"]
            for item in equipment
            if item["category"]
        ))

        # Последние движения товаров
        recent_movements = db.execute("""
            SELECT * FROM movements
            ORDER BY id DESC
            LIMIT 8
        """).fetchall()

        # Движения товаров за последние 7 дней
        chart_rows = db.execute("""
            SELECT
                DATE(created_at) AS movement_date,
                SUM(
                    CASE
                        WHEN movement_type = 'IN' THEN quantity
                        ELSE 0
                    END
                ) AS total_in,
                SUM(
                    CASE
                        WHEN movement_type = 'OUT' THEN quantity
                        ELSE 0
                    END
                ) AS total_out
            FROM movements
            WHERE DATE(created_at) >= ?
            GROUP BY DATE(created_at)
            ORDER BY movement_date
        """, (
            (datetime.now() - timedelta(days=6)).strftime("%Y-%m-%d"),
        )).fetchall()

        # Топ-10 товаров по количеству
        stock_chart_rows = db.execute("""
            SELECT name, quantity
            FROM equipment
            ORDER BY quantity DESC, name
            LIMIT 10
        """).fetchall()

    finally:
        db.close()

    # Подготавливаем данные за последние 7 дней
    movements_by_date = {
        row["movement_date"]: row
        for row in chart_rows
    }

    last_7_days = [
        datetime.now().date() - timedelta(days=i)
        for i in range(6, -1, -1)
    ]

    chart_labels = []
    chart_in = []
    chart_out = []

    for day in last_7_days:
        date_key = day.strftime("%Y-%m-%d")
        chart_labels.append(day.strftime("%d.%m"))

        row = movements_by_date.get(date_key)

        if row:
            chart_in.append(row["total_in"] or 0)
            chart_out.append(row["total_out"] or 0)
        else:
            chart_in.append(0)
            chart_out.append(0)

    # Данные для диаграммы запасов
    stock_chart_labels = [
        row["name"] for row in stock_chart_rows
    ]

    stock_chart_values = [
        row["quantity"] for row in stock_chart_rows
    ]

    # Данные для круговой диаграммы состояния склада
    stock_status_labels = [
        "Нет в наличии",
        "Мало на складе",
        "В норме"
    ]

    stock_status_values = [
        out_of_stock,
        low_stock - out_of_stock,
        normal_stock
    ]

    return render_template(
        "index.html",
        page="dashboard",

        equipment=equipment,
        low_stock_items=low_stock_items,

        total_items=total_items,
        total_quantity=total_quantity,
        low_stock=low_stock,
        categories_count=categories_count,
        out_of_stock=out_of_stock,
        normal_stock=normal_stock,

        recent_movements=recent_movements,

        chart_labels=chart_labels,
        chart_in=chart_in,
        chart_out=chart_out,

        stock_chart_labels=stock_chart_labels,
        stock_chart_values=stock_chart_values,

        stock_status_labels=stock_status_labels,
        stock_status_values=stock_status_values
    )




# --------------------------------------------------
# EQUIPMENT
# --------------------------------------------------

@app.route("/equipment")
@login_required
def equipment_page():
    search = request.args.get("search", "").strip()

    db = get_db()

    try:
        if search:
            equipment = db.execute("""
                SELECT * FROM equipment
                WHERE name LIKE ?
                   OR category LIKE ?
                   OR location LIKE ?
                ORDER BY id DESC
            """, (
                f"%{search}%",
                f"%{search}%",
                f"%{search}%"
            )).fetchall()

        else:
            equipment = db.execute("""
                SELECT * FROM equipment
                ORDER BY id DESC
            """).fetchall()

    finally:
        db.close()

    return render_template(
        "index.html",
        page="equipment",
        equipment=equipment,
        search=search
    )


@app.route("/equipment/add", methods=["POST"])
@admin_required
def add_equipment():
    name = request.form.get("name", "").strip()
    category = request.form.get("category", "").strip()
    location = request.form.get("location", "").strip()
    unit = request.form.get("unit", "pcs").strip() or "pcs"

    try:
        quantity = int(request.form.get("quantity", 0))
        min_quantity = int(request.form.get("min_quantity", 5))

    except (ValueError, TypeError):
        flash(tr("required"), "danger")
        return redirect(url_for("equipment_page"))

    if not name or quantity < 0 or min_quantity < 0:
        flash(tr("required"), "danger")
        return redirect(url_for("equipment_page"))

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    db = get_db()

    try:
        db.execute("""
            INSERT INTO equipment
            (name, category, quantity, min_quantity, unit, location, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            name,
            category,
            quantity,
            min_quantity,
            unit,
            location,
            now
        ))

        db.commit()

    except sqlite3.Error as error:
        db.rollback()
        print("DATABASE ERROR:", error)
        flash("Ошибка базы данных.", "danger")
        return redirect(url_for("equipment_page"))

    finally:
        db.close()

    flash(tr("saved"), "success")

    return redirect(url_for("equipment_page"))


@app.route("/equipment/edit/<int:item_id>", methods=["POST"])
@admin_required
def edit_equipment(item_id):
    name = request.form.get("name", "").strip()
    category = request.form.get("category", "").strip()
    location = request.form.get("location", "").strip()
    unit = request.form.get("unit", "pcs").strip() or "pcs"

    try:
        quantity = int(request.form.get("quantity", 0))
        min_quantity = int(request.form.get("min_quantity", 5))

    except (ValueError, TypeError):
        flash(tr("required"), "danger")
        return redirect(url_for("equipment_page"))

    if not name or quantity < 0 or min_quantity < 0:
        flash(tr("required"), "danger")
        return redirect(url_for("equipment_page"))

    db = get_db()

    try:
        db.execute("""
            UPDATE equipment
            SET name = ?,
                category = ?,
                quantity = ?,
                min_quantity = ?,
                unit = ?,
                location = ?
            WHERE id = ?
        """, (
            name,
            category,
            quantity,
            min_quantity,
            unit,
            location,
            item_id
        ))

        db.commit()

    except sqlite3.Error as error:
        db.rollback()
        print("DATABASE ERROR:", error)
        flash("Ошибка базы данных.", "danger")
        return redirect(url_for("equipment_page"))

    finally:
        db.close()

    flash(tr("saved"), "success")

    return redirect(url_for("equipment_page"))


@app.route("/equipment/delete/<int:item_id>", methods=["POST"])
@admin_required
def delete_equipment(item_id):
    db = get_db()

    try:
        db.execute(
            "DELETE FROM equipment WHERE id = ?",
            (item_id,)
        )

        db.commit()

    except sqlite3.Error as error:
        db.rollback()
        print("DATABASE ERROR:", error)
        flash("Ошибка базы данных.", "danger")
        return redirect(url_for("equipment_page"))

    finally:
        db.close()

    flash(tr("deleted"), "success")

    return redirect(url_for("equipment_page"))


# --------------------------------------------------
# STOCK MOVEMENTS
# --------------------------------------------------

@app.route("/movement", methods=["POST"])
@admin_required
def movement():
    try:
        equipment_id = int(
            request.form.get("equipment_id", 0)
        )

        quantity = int(
            request.form.get("quantity", 0)
        )

    except (ValueError, TypeError):
        flash(tr("required"), "danger")
        return redirect(url_for("dashboard"))

    movement_type = request.form.get("movement_type", "")
    note = request.form.get("note", "").strip()

    if quantity <= 0 or movement_type not in ("IN", "OUT"):
        flash(tr("required"), "danger")
        return redirect(url_for("dashboard"))

    db = get_db()

    try:
        # Lock database for this transaction
        db.execute("BEGIN IMMEDIATE")

        item = db.execute(
            "SELECT * FROM equipment WHERE id = ?",
            (equipment_id,)
        ).fetchone()

        if not item:
            db.rollback()
            flash(tr("required"), "danger")
            return redirect(url_for("dashboard"))

        if movement_type == "OUT" and item["quantity"] < quantity:
            db.rollback()
            flash(tr("not_enough"), "danger")
            return redirect(url_for("dashboard"))

        if movement_type == "IN":
            new_quantity = item["quantity"] + quantity
        else:
            new_quantity = item["quantity"] - quantity

        db.execute("""
            UPDATE equipment
            SET quantity = ?
            WHERE id = ?
        """, (
            new_quantity,
            equipment_id
        ))

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        db.execute("""
            INSERT INTO movements
            (
                equipment_id,
                equipment_name,
                movement_type,
                quantity,
                note,
                username,
                created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            equipment_id,
            item["name"],
            movement_type,
            quantity,
            note,
            session.get("username", ""),
            now
        ))

        db.commit()

        flash(tr("movement_saved"), "success")

    except sqlite3.Error as error:
        db.rollback()
        print("DATABASE ERROR:", error)
        flash(
            "Ошибка базы данных. Операция не выполнена.",
            "danger"
        )

    finally:
        db.close()

    return redirect(url_for("dashboard"))


# --------------------------------------------------
# HISTORY
# --------------------------------------------------

@app.route("/history")
@login_required
def history():
    db = get_db()

    try:
        movements = db.execute("""
            SELECT * FROM movements
            ORDER BY id DESC
        """).fetchall()

    finally:
        db.close()

    return render_template(
        "index.html",
        page="history",
        movements=movements
    )


# --------------------------------------------------
# EXCEL EXPORT
# --------------------------------------------------

@app.route("/export")
@login_required
def export_excel():
    db = get_db()

    try:
        equipment = db.execute("""
            SELECT
                name,
                category,
                quantity,
                min_quantity,
                unit,
                location,
                created_at
            FROM equipment
            ORDER BY name
        """).fetchall()

    finally:
        db.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Warehouse"

    headers = [
        tr("name"),
        tr("category"),
        tr("quantity"),
        tr("min_quantity"),
        tr("unit"),
        tr("location"),
        tr("date")
    ]

    sheet.append(headers)

    for cell in sheet[1]:
        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="5145CD"
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    for item in equipment:
        sheet.append(list(item))

    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = min(max_length + 4, 35)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="warehouse_report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# --------------------------------------------------
# REST API - LABORATORY WORK №8
# --------------------------------------------------

def api_login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return jsonify({
                "success": False,
                "error": "Authentication required"
            }), 401

        return view(*args, **kwargs)

    return wrapped


def api_admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return jsonify({
                "success": False,
                "error": "Authentication required"
            }), 401

        if session.get("role") != "admin":
            return jsonify({
                "success": False,
                "error": "Administrator access required"
            }), 403

        return view(*args, **kwargs)

    return wrapped


def api_error(message, status):
    return jsonify({
        "success": False,
        "error": message
    }), status


def get_api_json():
    if not request.is_json:
        return None, api_error(
            "Content-Type must be application/json",
            415
        )

    data = request.get_json(silent=True)

    if not isinstance(data, dict):
        return None, api_error(
            "Invalid or malformed JSON object",
            400
        )

    return data, None


def validate_equipment_data(data, existing=None):
    existing = dict(existing) if existing is not None else {}

    name = data.get("name", existing.get("name", ""))
    category = data.get("category", existing.get("category", ""))
    quantity = data.get("quantity", existing.get("quantity", 0))
    min_quantity = data.get(
        "min_quantity",
        existing.get("min_quantity", 5)
    )
    unit = data.get("unit", existing.get("unit", "pcs"))
    location = data.get("location", existing.get("location", ""))

    if not isinstance(name, str) or not name.strip():
        return None, "Name is required"

    if not isinstance(category, str):
        return None, "Category must be text"

    if not isinstance(unit, str) or not unit.strip():
        return None, "Unit must be a non-empty string"

    if not isinstance(location, str):
        return None, "Location must be text"

    if isinstance(quantity, bool) or not isinstance(quantity, int):
        return None, "Quantity must be an integer"

    if isinstance(min_quantity, bool) or not isinstance(min_quantity, int):
        return None, "Minimum quantity must be an integer"

    if quantity < 0 or min_quantity < 0:
        return None, "Quantities cannot be negative"

    return {
        "name": name.strip(),
        "category": category.strip(),
        "quantity": quantity,
        "min_quantity": min_quantity,
        "unit": unit.strip(),
        "location": location.strip()
    }, None


def equipment_to_dict(item):
    return {
        "id": item["id"],
        "name": item["name"],
        "category": item["category"],
        "quantity": item["quantity"],
        "min_quantity": item["min_quantity"],
        "unit": item["unit"],
        "location": item["location"],
        "created_at": item["created_at"]
    }


# GET - all equipment
@app.route("/api/equipment", methods=["GET"])
@api_login_required
def api_get_equipment():
    db = get_db()

    try:
        items = db.execute("""
            SELECT * FROM equipment
            ORDER BY id DESC
        """).fetchall()

        return jsonify({
            "success": True,
            "count": len(items),
            "equipment": [
                equipment_to_dict(item) for item in items
            ]
        }), 200

    except sqlite3.Error:
        return api_error("Database error", 500)

    finally:
        db.close()


# GET - one equipment item
@app.route("/api/equipment/<int:item_id>", methods=["GET"])
@api_login_required
def api_get_equipment_item(item_id):
    db = get_db()

    try:
        item = db.execute(
            "SELECT * FROM equipment WHERE id = ?",
            (item_id,)
        ).fetchone()

        if not item:
            return api_error("Equipment not found", 404)

        return jsonify({
            "success": True,
            "equipment": equipment_to_dict(item)
        }), 200

    except sqlite3.Error:
        return api_error("Database error", 500)

    finally:
        db.close()


# POST - create equipment
@app.route("/api/equipment", methods=["POST"])
@api_admin_required
def api_create_equipment():
    data, error_response = get_api_json()

    if error_response:
        return error_response

    values, error = validate_equipment_data(data)

    if error:
        return api_error(error, 400)

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    db = get_db()

    try:
        cursor = db.execute("""
            INSERT INTO equipment
            (
                name, category, quantity,
                min_quantity, unit, location, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            values["name"],
            values["category"],
            values["quantity"],
            values["min_quantity"],
            values["unit"],
            values["location"],
            now
        ))

        db.commit()

        item_id = cursor.lastrowid

        item = db.execute(
            "SELECT * FROM equipment WHERE id = ?",
            (item_id,)
        ).fetchone()

        return jsonify({
            "success": True,
            "message": "Equipment created",
            "equipment": equipment_to_dict(item)
        }), 201

    except sqlite3.Error:
        db.rollback()
        return api_error("Database error", 500)

    finally:
        db.close()


# PUT - update equipment
@app.route("/api/equipment/<int:item_id>", methods=["PUT"])
@api_admin_required
def api_update_equipment(item_id):
    data, error_response = get_api_json()

    if error_response:
        return error_response

    db = get_db()

    try:
        existing = db.execute(
            "SELECT * FROM equipment WHERE id = ?",
            (item_id,)
        ).fetchone()

        if not existing:
            return api_error("Equipment not found", 404)

        values, error = validate_equipment_data(data, existing)

        if error:
            return api_error(error, 400)

        db.execute("""
            UPDATE equipment
            SET name = ?,
                category = ?,
                quantity = ?,
                min_quantity = ?,
                unit = ?,
                location = ?
            WHERE id = ?
        """, (
            values["name"],
            values["category"],
            values["quantity"],
            values["min_quantity"],
            values["unit"],
            values["location"],
            item_id
        ))

        db.commit()

        updated = db.execute(
            "SELECT * FROM equipment WHERE id = ?",
            (item_id,)
        ).fetchone()

        return jsonify({
            "success": True,
            "message": "Equipment updated",
            "equipment": equipment_to_dict(updated)
        }), 200

    except sqlite3.Error:
        db.rollback()
        return api_error("Database error", 500)

    finally:
        db.close()


# DELETE - remove equipment
@app.route("/api/equipment/<int:item_id>", methods=["DELETE"])
@api_admin_required
def api_delete_equipment(item_id):
    db = get_db()

    try:
        item = db.execute(
            "SELECT id FROM equipment WHERE id = ?",
            (item_id,)
        ).fetchone()

        if not item:
            return api_error("Equipment not found", 404)

        db.execute(
            "DELETE FROM equipment WHERE id = ?",
            (item_id,)
        )

        db.commit()

        return jsonify({
            "success": True,
            "message": "Equipment deleted"
        }), 200

    except sqlite3.Error:
        db.rollback()
        return api_error("Database error", 500)

    finally:
        db.close()

# --------------------------------------------------
# ERROR PAGES
# --------------------------------------------------

@app.errorhandler(403)
def forbidden(_error):
    flash(tr("forbidden"), "danger")
    return redirect(url_for("dashboard"))


# --------------------------------------------------
# START APPLICATION
# --------------------------------------------------

if __name__ == "__main__":
    init_db()

    app.run(
        debug=True,
        use_reloader=False,
        threaded=False
    )
