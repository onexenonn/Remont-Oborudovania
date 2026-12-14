"""АИС «Ремонт оборудования» — учёт заявок на ремонт оборудования ООО «ПромТехСервис».

Запуск:  python -m pip install customtkinter openpyxl
         python repair_app.py
База данных repair_system.db создаётся рядом с файлом при первом запуске.
Администратор по умолчанию: логин qaz, пароль wsx.
"""
import calendar
import hashlib
import math
import shutil
import sys
import tempfile
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path

import customtkinter as ctk
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from PIL import Image, ImageDraw
except ImportError:
    Image = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

APP_NAME = "Ремонт оборудования"
COMPANY = "ООО «ПромТехСервис»"
DB_PATH = Path(__file__).with_name("repair_system.db")

STATUSES = ["Новая", "Принята в работу", "Назначен исполнитель", "Выполняется",
            "Ожидание материалов", "Выполнена", "Закрыта", "Отклонена"]
DONE_STATUSES = ("Выполнена", "Закрыта", "Отклонена")
PRIORITIES = ["Низкий", "Средний", "Высокий", "Критический"]
ROLES = ["Сотрудник", "Диспетчер", "Исполнитель", "Руководитель", "Администратор"]
EQUIPMENT_TYPES = ["Производственное оборудование", "Лабораторное оборудование",
                   "Электротехническая установка", "Компьютерная техника", "Периферийная техника",
                   "Система вентиляции", "Измерительный прибор", "Вспомогательное оборудование"]
DEPARTMENTS = ["Администрация", "Производственный отдел", "ИТ-отдел", "Ремонтная служба", "Лаборатория", "Склад"]
UNITS = ["шт", "кг", "л", "м", "компл."]
MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
MAX_YEARS_AHEAD = 50

PERMS = {
    "create": ("Сотрудник", "Диспетчер", "Администратор"),
    "assign": ("Диспетчер", "Администратор"),
    "status": ("Диспетчер", "Исполнитель", "Администратор"),
    "repair": ("Диспетчер", "Исполнитель", "Администратор"),
    "delete_request": ("Диспетчер", "Администратор"),
    "equipment": ("Диспетчер", "Администратор"),
    "users": ("Администратор",),
}


def can(user, action):
    return user["role"] in PERMS[action]


# ============================================================ ДАННЫЕ

def get_connection():
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def hash_password(password):
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def today_str():
    return datetime.now().strftime("%Y-%m-%d")


def valid_date(text):
    try:
        datetime.strptime(text, "%Y-%m-%d")
        return True
    except (ValueError, TypeError):
        return False


def max_due_date():
    today = datetime.now().date()
    try:
        return today.replace(year=today.year + MAX_YEARS_AHEAD)
    except ValueError:
        return today.replace(year=today.year + MAX_YEARS_AHEAD, day=28)


def database_is_old():
    connection = get_connection()
    tables = connection.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'requests'"
    ).fetchall()
    if not tables:
        connection.close()
        return False
    columns = [c["name"] for c in connection.execute("PRAGMA table_info(requests)").fetchall()]
    connection.close()
    required = ["number", "author_name", "equipment_id", "description", "priority", "status",
                "master_name", "due_date", "created_at", "closed_at", "repair_result"]
    return any(column not in columns for column in required)


def recreate_database():
    if DB_PATH.exists():
        backup = DB_PATH.with_name("repair_system_backup_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".db")
        shutil.copyfile(DB_PATH, backup)
    connection = get_connection()
    connection.executescript("""
        DROP TABLE IF EXISTS request_history;
        DROP TABLE IF EXISTS materials;
        DROP TABLE IF EXISTS comments;
        DROP TABLE IF EXISTS requests;
        DROP TABLE IF EXISTS equipment;
        DROP TABLE IF EXISTS users;
        DROP TABLE IF EXISTS departments;
    """)
    connection.commit()
    connection.close()


def init_database():
    if database_is_old():
        recreate_database()
    connection = get_connection()
    connection.executescript("""
        CREATE TABLE IF NOT EXISTS departments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE
        );
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL,
            department TEXT
        );
        CREATE TABLE IF NOT EXISTS equipment (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            inventory_number TEXT NOT NULL UNIQUE,
            model TEXT,
            location TEXT,
            equipment_type TEXT,
            department TEXT
        );
        CREATE TABLE IF NOT EXISTS requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            number TEXT NOT NULL UNIQUE,
            author_name TEXT NOT NULL,
            equipment_id INTEGER NOT NULL,
            description TEXT NOT NULL,
            priority TEXT NOT NULL,
            status TEXT NOT NULL,
            master_name TEXT,
            due_date TEXT,
            created_at TEXT NOT NULL,
            closed_at TEXT,
            repair_result TEXT,
            FOREIGN KEY(equipment_id) REFERENCES equipment(id)
        );
        CREATE TABLE IF NOT EXISTS comments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            request_id INTEGER NOT NULL,
            author_name TEXT NOT NULL,
            text TEXT NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY(request_id) REFERENCES requests(id)
        );
        CREATE TABLE IF NOT EXISTS materials (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            request_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            quantity REAL NOT NULL,
            unit TEXT,
            FOREIGN KEY(request_id) REFERENCES requests(id)
        );
        CREATE TABLE IF NOT EXISTS request_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            request_id INTEGER NOT NULL,
            user_name TEXT NOT NULL,
            old_status TEXT,
            new_status TEXT NOT NULL,
            comment TEXT,
            changed_at TEXT NOT NULL,
            FOREIGN KEY(request_id) REFERENCES requests(id)
        );
    """)
    for department in DEPARTMENTS:
        connection.execute("INSERT OR IGNORE INTO departments(name) VALUES (?)", (department,))
    connection.execute(
        "INSERT OR IGNORE INTO users (full_name, username, password_hash, role, department) VALUES (?, ?, ?, ?, ?)",
        ("Администратор системы", "qaz", hash_password("wsx"), "Администратор", "Администрация"))
    connection.execute(
        "INSERT OR IGNORE INTO equipment (name, inventory_number, model, location, equipment_type, department) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        ("Принтер HP LaserJet", "INV-001", "HP LaserJet Pro", "Кабинет 101", "Периферийная техника", "Производственный отдел"))
    connection.commit()
    connection.close()


def authenticate(username, password):
    connection = get_connection()
    user = connection.execute(
        "SELECT id, full_name, username, role, department FROM users WHERE username = ? AND password_hash = ?",
        (username, hash_password(password))).fetchone()
    connection.close()
    return dict(user) if user else None


# ---- пользователи
def get_users():
    connection = get_connection()
    rows = connection.execute(
        "SELECT id, full_name, username, role, department FROM users ORDER BY full_name").fetchall()
    connection.close()
    return [dict(r) for r in rows]


def get_masters():
    connection = get_connection()
    rows = connection.execute("SELECT full_name FROM users WHERE role = 'Исполнитель' ORDER BY full_name").fetchall()
    connection.close()
    return [r["full_name"] for r in rows]


def add_user(full_name, username, password, role, department):
    full_name, username = full_name.strip(), username.strip()
    if not full_name or not username:
        return False, "Заполните ФИО и логин."
    if len(password) < 4:
        return False, "Пароль должен содержать не менее 4 символов."
    if role not in ROLES:
        return False, "Выберите роль."
    connection = get_connection()
    try:
        connection.execute(
            "INSERT INTO users (full_name, username, password_hash, role, department) VALUES (?, ?, ?, ?, ?)",
            (full_name, username, hash_password(password), role, department))
        connection.commit()
        return True, "Пользователь добавлен."
    except sqlite3.IntegrityError:
        return False, "Пользователь с таким логином уже существует."
    finally:
        connection.close()


def _admin_count(connection):
    return connection.execute("SELECT COUNT(*) FROM users WHERE role = 'Администратор'").fetchone()[0]


def update_user(user_id, full_name, role, department):
    full_name = full_name.strip()
    if not full_name:
        return False, "Введите ФИО."
    connection = get_connection()
    current = connection.execute("SELECT role FROM users WHERE id = ?", (user_id,)).fetchone()
    if current and current["role"] == "Администратор" and role != "Администратор" and _admin_count(connection) <= 1:
        connection.close()
        return False, "Нельзя снять роль у последнего администратора."
    connection.execute("UPDATE users SET full_name = ?, role = ?, department = ? WHERE id = ?",
                       (full_name, role, department, user_id))
    connection.commit()
    connection.close()
    return True, "Данные пользователя обновлены."


def reset_password(user_id, new_password):
    if len(new_password) < 4:
        return False, "Пароль должен содержать не менее 4 символов."
    connection = get_connection()
    connection.execute("UPDATE users SET password_hash = ? WHERE id = ?", (hash_password(new_password), user_id))
    connection.commit()
    connection.close()
    return True, "Пароль изменён."


def delete_user(user_id, current_user):
    if user_id == current_user["id"]:
        return False, "Нельзя удалить собственную учётную запись."
    connection = get_connection()
    target = connection.execute("SELECT role FROM users WHERE id = ?", (user_id,)).fetchone()
    if target and target["role"] == "Администратор" and _admin_count(connection) <= 1:
        connection.close()
        return False, "Нельзя удалить последнего администратора."
    connection.execute("DELETE FROM users WHERE id = ?", (user_id,))
    connection.commit()
    connection.close()
    return True, "Пользователь удалён."


# ---- оборудование
def get_equipment():
    connection = get_connection()
    rows = connection.execute(
        "SELECT id, name, inventory_number, model, location, equipment_type, department FROM equipment ORDER BY name"
    ).fetchall()
    connection.close()
    return [dict(row) for row in rows]


def get_equipment_request_counts():
    connection = get_connection()
    rows = connection.execute("SELECT equipment_id, COUNT(*) AS total FROM requests GROUP BY equipment_id").fetchall()
    connection.close()
    return {r["equipment_id"]: r["total"] for r in rows}


def add_equipment(name, inventory_number, model, location, equipment_type, department):
    connection = get_connection()
    try:
        connection.execute(
            "INSERT INTO equipment (name, inventory_number, model, location, equipment_type, department) "
            "VALUES (?, ?, ?, ?, ?, ?)", (name, inventory_number, model, location, equipment_type, department))
        connection.commit()
        return True, "Оборудование добавлено."
    except sqlite3.IntegrityError:
        return False, "Оборудование с таким инвентарным номером уже существует."
    finally:
        connection.close()


def update_equipment(equipment_id, name, inventory_number, model, location, equipment_type, department):
    connection = get_connection()
    try:
        connection.execute(
            "UPDATE equipment SET name = ?, inventory_number = ?, model = ?, location = ?, "
            "equipment_type = ?, department = ? WHERE id = ?",
            (name, inventory_number, model, location, equipment_type, department, equipment_id))
        connection.commit()
        return True, "Данные оборудования обновлены."
    except sqlite3.IntegrityError:
        return False, "Оборудование с таким инвентарным номером уже существует."
    finally:
        connection.close()


def delete_equipment(equipment_id):
    connection = get_connection()
    count = connection.execute("SELECT COUNT(*) FROM requests WHERE equipment_id = ?", (equipment_id,)).fetchone()[0]
    if count > 0:
        connection.close()
        return False, "Нельзя удалить оборудование, связанное с заявками."
    connection.execute("DELETE FROM equipment WHERE id = ?", (equipment_id,))
    connection.commit()
    connection.close()
    return True, "Оборудование удалено."


# ---- заявки
def _log(connection, request_id, user_name, old_status, new_status, comment):
    connection.execute(
        "INSERT INTO request_history (request_id, user_name, old_status, new_status, comment, changed_at) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        (request_id, user_name, old_status, new_status, comment, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))


def create_request(user, equipment_id, description, priority, due_date):
    if due_date:
        if not valid_date(due_date):
            raise ValueError("Дата должна быть в формате ГГГГ-ММ-ДД")
        if due_date > max_due_date().strftime("%Y-%m-%d"):
            raise ValueError("Срок не может быть позже " + max_due_date().strftime("%d.%m.%Y") + " (не более 50 лет)")
    connection = get_connection()
    last_id = connection.execute("SELECT COALESCE(MAX(id), 0) FROM requests").fetchone()[0]
    number = "ЗР-" + datetime.now().strftime("%Y%m%d") + "-" + f"{last_id + 1:04d}"
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor = connection.execute(
        "INSERT INTO requests (number, author_name, equipment_id, description, priority, status, "
        "master_name, due_date, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (number, user["full_name"], equipment_id, description, priority, "Новая", None, due_date, created_at))
    _log(connection, cursor.lastrowid, user["full_name"], "—", "Новая", "Заявка создана")
    connection.commit()
    connection.close()
    return number


REQUEST_SELECT = """
    SELECT r.id, r.number, r.author_name, e.name AS equipment_name, e.inventory_number, e.location,
           r.description, r.priority, r.status, r.master_name, r.due_date, r.created_at
    FROM requests r JOIN equipment e ON e.id = r.equipment_id
"""


def get_requests(user):
    connection = get_connection()
    query, params = REQUEST_SELECT, []
    if user["role"] == "Сотрудник":
        query += " WHERE r.author_name = ?"
        params.append(user["full_name"])
    query += " ORDER BY r.created_at DESC, r.id DESC"
    rows = connection.execute(query, params).fetchall()
    connection.close()
    return [dict(row) for row in rows]


def get_request(request_id):
    connection = get_connection()
    row = connection.execute(
        "SELECT r.*, e.name AS equipment_name, e.inventory_number, e.location, e.equipment_type, e.department "
        "FROM requests r JOIN equipment e ON e.id = r.equipment_id WHERE r.id = ?", (request_id,)).fetchone()
    connection.close()
    return dict(row) if row else None


def get_comments(request_id):
    connection = get_connection()
    rows = connection.execute(
        "SELECT author_name, text, created_at FROM comments WHERE request_id = ? ORDER BY created_at, id",
        (request_id,)).fetchall()
    connection.close()
    return [dict(row) for row in rows]


def get_materials(request_id):
    connection = get_connection()
    rows = connection.execute(
        "SELECT name, quantity, unit FROM materials WHERE request_id = ? ORDER BY id", (request_id,)).fetchall()
    connection.close()
    return [dict(row) for row in rows]


def get_history(request_id):
    connection = get_connection()
    rows = connection.execute(
        "SELECT user_name, old_status, new_status, comment, changed_at FROM request_history "
        "WHERE request_id = ? ORDER BY changed_at DESC, id DESC", (request_id,)).fetchall()
    connection.close()
    return [dict(row) for row in rows]


def add_comment(request_id, user, text):
    connection = get_connection()
    connection.execute(
        "INSERT INTO comments (request_id, author_name, text, created_at) VALUES (?, ?, ?, ?)",
        (request_id, user["full_name"], text, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    connection.commit()
    connection.close()


def assign_master(request_id, user, master_name):
    connection = get_connection()
    old_status = connection.execute("SELECT status FROM requests WHERE id = ?", (request_id,)).fetchone()[0]
    new_status = "Назначен исполнитель" if old_status in ("Новая", "Принята в работу") else old_status
    connection.execute("UPDATE requests SET master_name = ?, status = ? WHERE id = ?",
                       (master_name, new_status, request_id))
    _log(connection, request_id, user["full_name"], old_status, new_status, f"Назначен исполнитель: {master_name}")
    connection.commit()
    connection.close()


def change_status(request_id, user, new_status, comment=""):
    if new_status not in STATUSES:
        raise ValueError("Неизвестный статус")
    connection = get_connection()
    old_status = connection.execute("SELECT status FROM requests WHERE id = ?", (request_id,)).fetchone()[0]
    closed_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S") if new_status in ("Выполнена", "Закрыта") else None
    connection.execute("UPDATE requests SET status = ?, closed_at = COALESCE(?, closed_at) WHERE id = ?",
                       (new_status, closed_at, request_id))
    _log(connection, request_id, user["full_name"], old_status, new_status, comment)
    connection.commit()
    connection.close()


def add_material(request_id, name, quantity, unit):
    connection = get_connection()
    connection.execute("INSERT INTO materials (request_id, name, quantity, unit) VALUES (?, ?, ?, ?)",
                       (request_id, name, quantity, unit))
    connection.commit()
    connection.close()


def save_repair_result(request_id, result):
    connection = get_connection()
    connection.execute("UPDATE requests SET repair_result = ? WHERE id = ?", (result, request_id))
    connection.commit()
    connection.close()


def delete_request(request_id):
    connection = get_connection()
    for table in ("comments", "materials", "request_history"):
        connection.execute(f"DELETE FROM {table} WHERE request_id = ?", (request_id,))
    connection.execute("DELETE FROM requests WHERE id = ?", (request_id,))
    connection.commit()
    connection.close()


def get_report_data():
    connection = get_connection()
    status_stats = connection.execute("SELECT status, COUNT(*) AS total FROM requests GROUP BY status").fetchall()
    priority_stats = connection.execute("SELECT priority, COUNT(*) AS total FROM requests GROUP BY priority").fetchall()
    equipment_stats = connection.execute(
        "SELECT e.name AS equipment, COUNT(r.id) AS total FROM requests r JOIN equipment e ON e.id = r.equipment_id "
        "GROUP BY e.name ORDER BY total DESC").fetchall()
    connection.close()
    return [dict(r) for r in status_stats], [dict(r) for r in priority_stats], [dict(r) for r in equipment_stats]


def get_overdue_requests():
    connection = get_connection()
    rows = connection.execute(
        "SELECT r.id, r.number, e.name AS equipment, r.status, r.priority, r.master_name, r.due_date "
        "FROM requests r JOIN equipment e ON e.id = r.equipment_id "
        "WHERE r.due_date IS NOT NULL AND r.due_date < ? AND r.status NOT IN ('Выполнена', 'Закрыта', 'Отклонена') "
        "ORDER BY r.due_date", (today_str(),)).fetchall()
    connection.close()
    return [dict(row) for row in rows]


def export_report_xlsx(path):
    if not OPENPYXL_AVAILABLE:
        raise ImportError("openpyxl")
    status_stats, priority_stats, equipment_stats = get_report_data()
    head_fill = PatternFill("solid", fgColor="5B21B6")
    head_font = Font(bold=True, color="FFFFFF")
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Сводка"
    sheet["A1"] = "Отчёт по заявкам на ремонт оборудования"
    sheet["A1"].font = Font(bold=True, size=14)
    sheet["A2"] = "Сформирован: " + datetime.now().strftime("%d.%m.%Y %H:%M")
    row = 4
    for title, caption, data, key in (("Статус", "Количество", status_stats, "status"),
                                      ("Приоритет", "Количество", priority_stats, "priority"),
                                      ("Оборудование", "Количество заявок", equipment_stats, "equipment")):
        sheet.cell(row=row, column=1, value=title)
        sheet.cell(row=row, column=2, value=caption)
        for column in (1, 2):
            sheet.cell(row=row, column=column).fill = head_fill
            sheet.cell(row=row, column=column).font = head_font
        row += 1
        for item in data:
            sheet.cell(row=row, column=1, value=item[key])
            sheet.cell(row=row, column=2, value=item["total"])
            row += 1
        row += 1
    sheet.column_dimensions["A"].width = 40
    sheet.column_dimensions["B"].width = 22
    connection = get_connection()
    rows = connection.execute(
        "SELECT r.number, e.name, e.inventory_number, r.author_name, r.master_name, r.priority, r.status, "
        "r.due_date, r.created_at, r.closed_at, r.repair_result, r.description "
        "FROM requests r JOIN equipment e ON e.id = r.equipment_id ORDER BY r.created_at DESC").fetchall()
    connection.close()
    detail = workbook.create_sheet("Заявки")
    headers = ["Номер", "Оборудование", "Инв. номер", "Заявитель", "Исполнитель", "Приоритет", "Статус",
               "Срок", "Создана", "Закрыта", "Результат ремонта", "Описание"]
    detail.append(headers)
    for column, width in enumerate((20, 28, 14, 24, 24, 13, 22, 12, 19, 19, 36, 48), 1):
        cell = detail.cell(row=1, column=column)
        cell.fill, cell.font = head_fill, head_font
        cell.alignment = Alignment(vertical="center")
        detail.column_dimensions[cell.column_letter].width = width
    for r in rows:
        detail.append([r[i] if r[i] is not None else "" for i in range(12)])
    detail.freeze_panes = "A2"
    detail.auto_filter.ref = detail.dimensions
    workbook.save(path)


# ============================================================ ОФОРМЛЕНИЕ

C = dict(
    bg="#F5F3FF", card="#FFFFFF", border="#E4DFF5", text="#1E1B2E", muted="#6B6485",
    sidebar="#2E1065", sidebar_hover="#4C1D95", sidebar_text="#DDD6FE",
    primary="#5B21B6", primary_hover="#4C1D95", primary_soft="#EDE9FE",
    accent="#F97316", accent_hover="#EA580C",
    danger="#DC2626", danger_hover="#B91C1C", warn="#F59E0B", ok="#10B981", info="#3B82F6",
)
STATUS_COLORS = {
    "Новая": "#3B82F6", "Принята в работу": "#8B5CF6", "Назначен исполнитель": "#6366F1",
    "Выполняется": "#F59E0B", "Ожидание материалов": "#F97316", "Выполнена": "#10B981",
    "Закрыта": "#64748B", "Отклонена": "#EF4444",
}
STATUS_TINT = {
    "Новая": "#EFF6FF", "Принята в работу": "#F5F3FF", "Назначен исполнитель": "#EEF2FF",
    "Выполняется": "#FFFBEB", "Ожидание материалов": "#FFF7ED", "Выполнена": "#ECFDF5",
    "Закрыта": "#F8FAFC", "Отклонена": "#FEF2F2",
}
PRIORITY_COLORS = {"Низкий": "#64748B", "Средний": "#3B82F6", "Высокий": "#F59E0B", "Критический": "#EF4444"}
STATUS_TAG = {status: "st%d" % i for i, status in enumerate(STATUSES)}
ALL_STATUSES, ALL_PRIORITIES, ALL_TYPES = "Все статусы", "Все приоритеты", "Все типы"


def F(size=13, bold=False):
    return ctk.CTkFont(family="Segoe UI", size=size, weight="bold" if bold else "normal")


def make_logo(size=256):
    s = size * 4
    tile = Image.new("RGBA", (s, s))
    painter = ImageDraw.Draw(tile)
    for y in range(s):
        t = y / s
        painter.line([(0, y), (s, y)], fill=(int(251 - 17 * t), int(146 - 58 * t), int(60 - 48 * t), 255))
    mask = Image.new("L", (s, s), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, s - 1, s - 1], radius=int(s * 0.22), fill=255)
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    img.paste(tile, (0, 0), mask)
    d = ImageDraw.Draw(img)
    c, big, small, points = s / 2, s * 0.30, s * 0.235, []
    for i in range(8):
        a = 2 * math.pi * i / 8
        for da, rad in ((-0.20, small), (-0.13, big), (0.13, big), (0.20, small)):
            points.append((c + rad * math.cos(a + da), c + rad * math.sin(a + da)))
    d.polygon(points, fill=(255, 255, 255, 255))
    d.ellipse([c - small * 0.8, c - small * 0.8, c + small * 0.8, c + small * 0.8], fill=(255, 255, 255, 255))
    d.ellipse([c - s * 0.15, c - s * 0.15, c + s * 0.15, c + s * 0.15], fill=(76, 29, 149, 255))
    d.ellipse([c - s * 0.055, c - s * 0.055, c + s * 0.055, c + s * 0.055], fill=(255, 255, 255, 255))
    d.rounded_rectangle([s * 0.30, s * 0.86, s * 0.70, s * 0.90], radius=int(s * 0.02), fill=(76, 29, 149, 255))
    return img.resize((size, size), Image.LANCZOS)


def brand_logo(master, size, bg):
    """Логотип рисуется прямо на холсте Tk: оранжевая плитка, белая шестерёнка, фиолетовые детали."""
    try:
        scale = float(master._get_widget_scaling())
    except Exception:
        scale = 1.0
    s = max(24, int(size * scale))
    canvas = tk.Canvas(master, width=s, height=s, bg=bg, highlightthickness=0, bd=0)
    r = s * 0.22
    canvas.create_polygon([r, 0, s - r, 0, s, 0, s, r, s, s - r, s, s, s - r, s, r, s, 0, s, 0, s - r, 0, r, 0, 0],
                          smooth=True, fill="#F97316", outline="")
    c, big, small, points = s / 2, s * 0.30, s * 0.235, []
    for i in range(8):
        a = 2 * math.pi * i / 8
        for da, rad in ((-0.20, small), (-0.13, big), (0.13, big), (0.20, small)):
            points += [c + rad * math.cos(a + da), c + rad * math.sin(a + da)]
    canvas.create_polygon(points, fill="#FFFFFF", outline="")
    canvas.create_oval(c - small * 0.8, c - small * 0.8, c + small * 0.8, c + small * 0.8, fill="#FFFFFF", outline="")
    canvas.create_oval(c - s * 0.15, c - s * 0.15, c + s * 0.15, c + s * 0.15, fill="#4C1D95", outline="")
    canvas.create_oval(c - s * 0.055, c - s * 0.055, c + s * 0.055, c + s * 0.055, fill="#FFFFFF", outline="")
    canvas.create_rectangle(s * 0.30, s * 0.86, s * 0.70, s * 0.90, fill="#4C1D95", outline="")
    return canvas


def lbl(master, text, size=13, bold=False, color=None, **kw):
    return ctk.CTkLabel(master, text=text, font=F(size, bold), text_color=color or C["text"], **kw)


def btn(master, text, command, kind="primary", width=140, height=38, **kw):
    styles = {
        "primary": dict(fg_color=C["primary"], hover_color=C["primary_hover"], text_color="#FFFFFF"),
        "accent": dict(fg_color=C["accent"], hover_color=C["accent_hover"], text_color="#FFFFFF"),
        "secondary": dict(fg_color="#FFFFFF", hover_color="#F5F3FF", text_color=C["text"],
                          border_width=1, border_color=C["border"]),
        "danger": dict(fg_color=C["danger"], hover_color=C["danger_hover"], text_color="#FFFFFF"),
        "ghost": dict(fg_color="transparent", hover_color="#EDE9FE", text_color=C["muted"]),
    }
    options = dict(styles[kind])
    options.update(kw)
    return ctk.CTkButton(master, text=text, command=command, width=width, height=height,
                         corner_radius=10, font=F(13, True), **options)


def entry(master, placeholder="", width=240, height=40, **kw):
    widget = ctk.CTkEntry(master, placeholder_text=placeholder, width=width, height=height, corner_radius=10,
                          border_width=1, border_color=C["border"], fg_color="#FFFFFF", text_color=C["text"],
                          font=F(13), **kw)
    history = {"items": [""], "pos": 0, "skip": False}

    def remember(event=None):
        if history["skip"]:
            return
        text = widget.get()
        if text != history["items"][history["pos"]]:
            del history["items"][history["pos"] + 1:]
            history["items"].append(text)
            history["pos"] = len(history["items"]) - 1

    def jump(step):
        pos = history["pos"] + step
        if 0 <= pos < len(history["items"]):
            history["pos"], history["skip"] = pos, True
            widget.delete(0, "end")
            widget.insert(0, history["items"][pos])
            history["skip"] = False

    widget.bind("<KeyRelease>", remember)
    widget.bind("<ButtonRelease-1>", remember)
    widget.undo = lambda: jump(-1)
    widget.redo = lambda: jump(1)
    return widget


def combo(master, values, width=240, height=40, command=None, state="readonly"):
    return Select(master, values, width=width, height=height, command=command)


class Select(ctk.CTkFrame):
    """Выпадающий список с аккуратной стрелкой-шевроном."""

    def __init__(self, master, values, width=240, height=40, command=None, placeholder=""):
        super().__init__(master, width=width, height=height, corner_radius=10, border_width=1,
                         border_color=C["border"], fg_color="#FFFFFF")
        self._values, self._command, self._placeholder = list(values), command, placeholder
        self._value, self._disabled, self._ah = "", False, max(10, height - 10)
        self.pack_propagate(False)
        self.label = ctk.CTkLabel(self, text="", anchor="w", font=F(13), text_color=C["text"])
        self.label.pack(side="left", fill="both", expand=True, padx=(12, 0))
        self.arrow = tk.Canvas(self, width=28, height=self._ah, bg="#FFFFFF", highlightthickness=0, bd=0)
        self.arrow.pack(side="right", padx=(0, 4), pady=4)
        for widget in (self, self.label, self.arrow):
            widget.bind("<Button-1>", self.open)
        self.set(self._values[0] if self._values else "")

    def draw_arrow(self, color):
        self.arrow.delete("all")
        cy = self._ah / 2
        self.arrow.create_line(8, cy - 3, 14, cy + 3, 20, cy - 3, fill=color, width=2, capstyle="round", joinstyle="round")

    def refresh_look(self):
        muted = self._disabled or not self._value
        self.label.configure(text=self._value or self._placeholder, text_color=C["muted"] if muted else C["text"])
        self.draw_arrow("#A39BC0" if self._disabled else C["primary"])

    def open(self, event=None):
        if self._disabled or not self._values:
            return
        menu = tk.Menu(self, tearoff=0, font=("Segoe UI", 11), bg="#FFFFFF", fg=C["text"], bd=0,
                       activebackground=C["primary_soft"], activeforeground=C["primary"])
        many = len(self._values) > 14
        for i, value in enumerate(self._values):
            menu.add_command(label="  " + value + "  ", command=lambda v=value: self.choose(v),
                             columnbreak=bool(many and i and i % 12 == 0))
        try:
            menu.tk_popup(self.winfo_rootx(), self.winfo_rooty() + self.winfo_height())
        finally:
            menu.grab_release()

    def choose(self, value):
        self.set(value)
        if self._command:
            self._command(value)

    def get(self):
        return self._value

    def set(self, value):
        self._value = value
        self.refresh_look()

    def configure(self, **kw):
        if "values" in kw:
            self._values = list(kw.pop("values"))
        if "state" in kw:
            self._disabled = kw.pop("state") == "disabled"
            self.refresh_look()
        if kw:
            super().configure(**kw)


class Card(ctk.CTkFrame):
    def __init__(self, master, **kw):
        options = dict(fg_color=C["card"], corner_radius=14, border_width=1, border_color=C["border"])
        options.update(kw)
        super().__init__(master, **options)


def fmt_dt(value):
    try:
        return datetime.strptime(value, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
    except (ValueError, TypeError):
        return value or "—"


def fmt_date(value):
    try:
        return datetime.strptime(value, "%Y-%m-%d").strftime("%d.%m.%Y")
    except (ValueError, TypeError):
        return value or "—"


def is_overdue(request):
    due = request.get("due_date")
    return bool(due) and due < today_str() and request.get("status") not in DONE_STATUSES


def initials(name):
    parts = [p for p in (name or "").split() if p]
    return "".join(p[0].upper() for p in parts[:2]) or "?"


def setup_styles(root):
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("App.Treeview", background="#FFFFFF", fieldbackground="#FFFFFF", foreground=C["text"],
                    rowheight=36, borderwidth=0, font=("Segoe UI", 11))
    style.configure("App.Treeview.Heading", background="#EDE9FE", foreground="#4C1D95",
                    font=("Segoe UI", 11, "bold"), relief="flat", padding=(8, 9))
    style.map("App.Treeview.Heading", background=[("active", "#DDD6FE")])


class DataTable(ctk.CTkFrame):
    """Таблица на ttk.Treeview с цветными строками, сортировкой и пустым состоянием."""

    def __init__(self, master, columns, height=10, empty_text="Нет данных", on_open=None, on_context=None):
        super().__init__(master, fg_color="transparent")
        self.columns = columns
        self.titles = {c[0]: c[1] for c in columns}
        self._data, self._order, self._sel, self._sort = {}, [], None, (None, False)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(self, columns=[c[0] for c in columns], show="headings", selectmode="browse",
                                 height=height, style="App.Treeview")
        for cid, title, width, anchor in columns:
            self.tree.heading(cid, text=title, command=lambda c=cid: self.sort_by(c))
            self.tree.column(cid, width=width, minwidth=50, anchor=anchor, stretch=True)
        scroll = ctk.CTkScrollbar(self, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns", padx=(4, 0))
        for status, tag in STATUS_TAG.items():
            self.tree.tag_configure(tag, background=STATUS_TINT[status], foreground=C["text"])
        self.tree.tag_configure("plain", background="#FFFFFF", foreground=C["text"])
        self.tree.tag_configure("overdue", background="#FEE2E2", foreground="#B91C1C")
        self.tree.tag_configure("sel", background="#FED7AA", foreground="#1E1B2E")
        self.empty = ctk.CTkLabel(self, text=empty_text, font=F(14), text_color=C["muted"], fg_color="#FFFFFF")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        if on_open:
            self.tree.bind("<Double-1>", lambda e: on_open())
            self.tree.bind("<Return>", lambda e: on_open())
        if on_context:
            self.tree.bind("<Button-3>", self._context(on_context))

    def _context(self, callback):
        def handler(event):
            iid = self.tree.identify_row(event.y)
            if iid:
                self.tree.selection_set(iid)
                callback(event)
        return handler

    def _on_select(self, event=None):
        if self._sel in self._data:
            self.tree.item(self._sel, tags=(self._data[self._sel][1],))
        current = self.tree.selection()
        self._sel = current[0] if current else None
        if self._sel:
            self.tree.item(self._sel, tags=("sel",))

    def set_rows(self, rows):
        """rows: список (iid, значения, тег, ключи сортировки)."""
        self.tree.delete(*self.tree.get_children())
        self._data = {iid: (values, tag, keys) for iid, values, tag, keys in rows}
        self._order = [iid for iid, _, _, _ in rows]
        self._sel = None
        self._sort = (None, False)
        for cid in self.titles:
            self.tree.heading(cid, text=self.titles[cid])
        self._fill()

    def _fill(self):
        self.tree.delete(*self.tree.get_children())
        for iid in self._order:
            values, tag, _ = self._data[iid]
            self.tree.insert("", "end", iid=iid, values=values, tags=(tag,))
        if self._order:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.5, anchor="center")

    def sort_by(self, column):
        index = [c[0] for c in self.columns].index(column)
        reverse = (self._sort[0] == column and not self._sort[1])
        self._order.sort(key=lambda i: (self._data[i][2][index] if self._data[i][2] else str(self._data[i][0][index]).lower()),
                         reverse=reverse)
        self._sort = (column, reverse)
        for cid in self.titles:
            arrow = (" ↓" if reverse else " ↑") if cid == column else ""
            self.tree.heading(cid, text=self.titles[cid] + arrow)
        self._sel = None
        self._fill()

    def selected(self):
        current = self.tree.selection()
        return current[0] if current else None


class Pill(ctk.CTkLabel):
    def __init__(self, master, text="", color="#64748B"):
        super().__init__(master, text="  " + text + "  ", fg_color=color, text_color="#FFFFFF", corner_radius=12,
                         font=F(12, True), height=26)

    def set(self, text, color):
        self.configure(text="  " + text + "  ", fg_color=color)


class KPI(Card):
    def __init__(self, master, title, color, hint=""):
        super().__init__(master, corner_radius=12, height=72)
        self.grid_propagate(False)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        ctk.CTkFrame(self, width=4, fg_color=color, corner_radius=2).grid(row=0, column=0, sticky="ns", padx=(10, 0), pady=11)
        inner = ctk.CTkFrame(self, fg_color="transparent")
        inner.grid(row=0, column=1, sticky="w", padx=10)
        lbl(inner, title, 12, color=C["muted"]).pack(anchor="w")
        self.value = lbl(inner, "0", 22, True)
        self.value.pack(anchor="w")

    def set(self, value, hint=None):
        self.value.configure(text=str(value))


class BarList(ctk.CTkFrame):
    def __init__(self, master, label_width=190):
        super().__init__(master, fg_color="transparent")
        self.label_width = label_width
        self.grid_columnconfigure(1, weight=1)

    def set(self, items):
        for widget in self.winfo_children():
            widget.destroy()
        if not items:
            lbl(self, "Нет данных", 13, color=C["muted"]).grid(row=0, column=0, sticky="w")
            return
        top = max(value for _, value, _ in items) or 1
        for i, (name, value, color) in enumerate(items):
            lbl(self, name, 12, width=self.label_width, anchor="w").grid(row=i, column=0, sticky="w", padx=(0, 12), pady=5)
            bar = ctk.CTkProgressBar(self, height=10, corner_radius=5, progress_color=color, fg_color="#E2E8F0")
            bar.set(value / top)
            bar.grid(row=i, column=1, sticky="ew", pady=5)
            lbl(self, str(value), 12, True, width=36, anchor="e").grid(row=i, column=2, sticky="e", padx=(12, 0), pady=5)


# ============================================================ ДИАЛОГИ

class Dialog(ctk.CTkToplevel):
    def __init__(self, app, title, width, height, resizable=False):
        super().__init__(app)
        self.app = app
        self.title(title)
        self.configure(fg_color=C["bg"])
        w = min(width, max(600, app.winfo_screenwidth() - 80))
        h = min(height, max(480, app.winfo_screenheight() - 110))
        x = max(0, (app.winfo_screenwidth() - w) // 2)
        y = max(0, (app.winfo_screenheight() - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.resizable(resizable, resizable)
        self.transient(app)
        self.bind("<Escape>", lambda e: self.destroy())
        self.after(150, self._focus)

    def _focus(self):
        try:
            self.lift()
            self.focus_force()
            self.grab_set()
        except tk.TclError:
            pass

    def head(self, parent, title, subtitle=""):
        lbl(parent, title, 22, True).pack(anchor="w", padx=28, pady=(24, 0))
        if subtitle:
            lbl(parent, subtitle, 13, color=C["muted"]).pack(anchor="w", padx=28, pady=(2, 0))

    def field(self, parent, text):
        lbl(parent, text, 12, True, C["muted"]).pack(anchor="w", padx=28, pady=(14, 4))

    def footer(self, parent, ok_text, ok_command, ok_kind="primary"):
        self.err = lbl(parent, "", 12, True, C["danger"])
        self.err.pack(anchor="w", padx=28, pady=(10, 0))
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=28, pady=(8, 24))
        btn(row, ok_text, ok_command, ok_kind, width=190, height=42).pack(side="right")
        btn(row, "Отмена", self.destroy, "secondary", width=110, height=42).pack(side="right", padx=(0, 10))

    def fail(self, text):
        self.err.configure(text=text)


class DateField(ctk.CTkFrame):
    """Выбор даты из списков «день», «месяц», «год»: ввести произвольный текст нельзя."""

    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        today = datetime.now().date()
        self.day = combo(self, [f"{d:02d}" for d in range(1, 32)], width=80)
        self.month = combo(self, MONTHS, width=150, command=lambda v: self.fix_days())
        self.year = combo(self, [str(y) for y in range(today.year, max_due_date().year + 1)], width=100,
                          command=lambda v: self.fix_days())
        self.none_var = tk.IntVar(value=0)
        self.none_box = ctk.CTkCheckBox(self, text="Без срока", variable=self.none_var, command=self.toggle, font=F(13),
                                        fg_color=C["primary"], hover_color=C["primary_hover"])
        self.day.pack(side="left")
        self.month.pack(side="left", padx=(8, 0))
        self.year.pack(side="left", padx=(8, 0))
        self.none_box.pack(side="left", padx=(16, 0))
        self.set_days(3)

    def fix_days(self):
        count = calendar.monthrange(int(self.year.get()), MONTHS.index(self.month.get()) + 1)[1]
        current = int(self.day.get() or 1)
        self.day.configure(values=[f"{d:02d}" for d in range(1, count + 1)])
        if current > count:
            self.day.set(f"{count:02d}")

    def set_date(self, date):
        self.none_var.set(0)
        self.toggle()
        self.year.set(str(date.year))
        self.month.set(MONTHS[date.month - 1])
        self.day.set(f"{date.day:02d}")
        self.fix_days()

    def set_days(self, days):
        self.set_date(datetime.now().date() + timedelta(days=days))

    def clear(self):
        self.none_var.set(1)
        self.toggle()

    def toggle(self):
        state = "disabled" if self.none_var.get() else "readonly"
        for widget in (self.day, self.month, self.year):
            widget.configure(state=state)

    def get(self):
        if self.none_var.get():
            return None
        return f"{int(self.year.get()):04d}-{MONTHS.index(self.month.get()) + 1:02d}-{int(self.day.get()):02d}"


class CreateRequestDialog(Dialog):
    def __init__(self, app, on_saved):
        super().__init__(app, "Новая заявка", 660, 780)
        self.on_saved = on_saved
        card = Card(self)
        card.pack(fill="both", expand=True, padx=20, pady=20)
        self.head(card, "Новая заявка на ремонт", "Опишите неисправность — номер присвоится автоматически")
        self.items = get_equipment()
        self.labels = {f"{e['name']}  ({e['inventory_number']})": e["id"] for e in self.items}
        self.field(card, "ОБОРУДОВАНИЕ")
        self.equipment = combo(card, list(self.labels) or ["Справочник оборудования пуст"], width=600)
        self.equipment.pack(padx=28, anchor="w")
        if self.labels:
            self.equipment.set(next(iter(self.labels)))
        self.field(card, "ПРИОРИТЕТ")
        self.priority = ctk.CTkSegmentedButton(card, values=PRIORITIES, height=38, font=F(13, True),
                                               selected_color=C["primary"], selected_hover_color=C["primary_hover"])
        self.priority.set("Средний")
        self.priority.pack(padx=28, anchor="w", fill="x")
        self.field(card, "ОПИСАНИЕ НЕИСПРАВНОСТИ")
        self.description = ctk.CTkTextbox(card, undo=True, height=130, corner_radius=10, border_width=1,
                                          border_color=C["border"], fg_color="#FFFFFF", font=F(13))
        self.description.pack(padx=28, fill="x")
        self.field(card, "ПЛАНОВАЯ ДАТА ВЫПОЛНЕНИЯ")
        self.due = DateField(card)
        self.due.pack(padx=28, anchor="w")
        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(padx=28, anchor="w", pady=(8, 0))
        for text, days in (("Сегодня", 0), ("+1 день", 1), ("+3 дня", 3), ("+7 дней", 7), ("+30 дней", 30)):
            btn(row, text, lambda d=days: self.due.set_days(d), "secondary", width=84, height=34).pack(side="left", padx=(0, 8))
        self.footer(card, "Создать заявку", self.save)
        self.after(300, self.description.focus)

    def save(self):
        equipment_id = self.labels.get(self.equipment.get())
        description = self.description.get("1.0", "end").strip()
        due = self.due.get()
        if not equipment_id:
            return self.fail("Выберите оборудование из списка.")
        if len(description) < 5:
            return self.fail("Опишите неисправность (не менее 5 символов).")
        if due and due > max_due_date().strftime("%Y-%m-%d"):
            return self.fail("Срок не может быть позже " + max_due_date().strftime("%d.%m.%Y") + " (не более 50 лет).")
        if due and due < today_str():
            if not messagebox.askyesno("Срок уже прошёл", "Указанная дата раньше сегодняшней — заявка сразу "
                                       "будет считаться просроченной. Продолжить?", parent=self):
                return
        number = create_request(self.app.user, equipment_id, description, self.priority.get(), due)
        self.destroy()
        self.on_saved(number)


class RequestDialog(Dialog):
    def __init__(self, app, request_id, on_change):
        super().__init__(app, "Карточка заявки", 1140, 780, resizable=True)
        self.rid, self.on_change, self.user = request_id, on_change, app.user
        self.rights = {k: can(self.user, k) for k in ("assign", "status", "repair")}
        body = ctk.CTkScrollableFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=14, pady=12)
        body.grid_columnconfigure(0, weight=3, uniform="col")
        body.grid_columnconfigure(1, weight=2, uniform="col")
        self.body = body
        self.build_header(body)
        self.build_left(body)
        self.build_right(body)
        self.load()

    # --- каркас
    def build_header(self, body):
        head = Card(body)
        head.grid(row=0, column=0, columnspan=2, sticky="ew", padx=6, pady=(0, 12))
        head.grid_columnconfigure(0, weight=1)
        left = ctk.CTkFrame(head, fg_color="transparent")
        left.grid(row=0, column=0, sticky="w", padx=22, pady=16)
        self.h_number = lbl(left, "", 24, True)
        self.h_number.pack(anchor="w")
        self.h_sub = lbl(left, "", 13, color=C["muted"])
        self.h_sub.pack(anchor="w")
        pills = ctk.CTkFrame(head, fg_color="transparent")
        pills.grid(row=0, column=1, sticky="e", padx=22)
        self.p_status = Pill(pills)
        self.p_status.pack(side="left", padx=4)
        self.p_priority = Pill(pills)
        self.p_priority.pack(side="left", padx=4)
        self.p_over = Pill(pills, "Просрочена", C["danger"])

    def build_left(self, body):
        left = ctk.CTkFrame(body, fg_color="transparent")
        left.grid(row=1, column=0, sticky="nsew", padx=6)
        info = Card(left)
        info.pack(fill="x", pady=(0, 12))
        lbl(info, "Сведения", 15, True).grid(row=0, column=0, columnspan=2, sticky="w", padx=20, pady=(16, 8))
        self.info = {}
        for i, key in enumerate(("Оборудование", "Инв. номер", "Тип", "Подразделение", "Местоположение", "Заявитель",
                                 "Исполнитель", "Создана", "Срок", "Закрыта"), 1):
            lbl(info, key, 12, color=C["muted"], width=130, anchor="w").grid(row=i, column=0, sticky="w", padx=(20, 0), pady=3)
            self.info[key] = lbl(info, "", 13, anchor="w", justify="left", wraplength=360)
            self.info[key].grid(row=i, column=1, sticky="w", padx=8, pady=3)
        ctk.CTkFrame(info, height=10, fg_color="transparent").grid(row=11, column=0)
        desc = Card(left)
        desc.pack(fill="x", pady=(0, 12))
        lbl(desc, "Описание неисправности", 15, True).pack(anchor="w", padx=20, pady=(16, 6))
        self.desc = lbl(desc, "", 13, justify="left", anchor="w", wraplength=520)
        self.desc.pack(anchor="w", padx=20, pady=(0, 16))
        res = Card(left)
        res.pack(fill="x")
        lbl(res, "Результат ремонта", 15, True).pack(anchor="w", padx=20, pady=(16, 6))
        self.result = ctk.CTkTextbox(res, undo=True, height=110, corner_radius=10, border_width=1, border_color=C["border"],
                                     fg_color="#FFFFFF", font=F(13))
        self.result.pack(fill="x", padx=20)
        if self.rights["repair"]:
            btn(res, "Сохранить результат", self.save_result, width=190).pack(anchor="e", padx=20, pady=14)
        else:
            ctk.CTkFrame(res, height=14, fg_color="transparent").pack()

    def build_right(self, body):
        right = ctk.CTkFrame(body, fg_color="transparent")
        right.grid(row=1, column=1, sticky="nsew", padx=6)
        manage = Card(right)
        manage.pack(fill="x", pady=(0, 12))
        lbl(manage, "Управление заявкой", 15, True).pack(anchor="w", padx=20, pady=(16, 4))
        if self.rights["assign"]:
            lbl(manage, "ИСПОЛНИТЕЛЬ", 11, True, C["muted"]).pack(anchor="w", padx=20, pady=(8, 4))
            row = ctk.CTkFrame(manage, fg_color="transparent")
            row.pack(fill="x", padx=20)
            self.master_box = Select(row, get_masters(), width=210, placeholder="Выберите исполнителя")
            self.master_box.set("")
            self.master_box.pack(side="left")
            btn(row, "Назначить", self.assign, width=110).pack(side="left", padx=(8, 0))
        if self.rights["status"]:
            lbl(manage, "СТАТУС", 11, True, C["muted"]).pack(anchor="w", padx=20, pady=(12, 4))
            self.status_box = combo(manage, STATUSES, width=330)
            self.status_box.pack(anchor="w", padx=20)
            self.status_comment = entry(manage, "Комментарий к изменению (необязательно)", width=330)
            self.status_comment.pack(anchor="w", padx=20, pady=(8, 0))
            btn(manage, "Применить статус", self.apply_status, width=330).pack(anchor="w", padx=20, pady=(10, 0))
        if not self.rights["assign"] and not self.rights["status"]:
            lbl(manage, "Для вашей роли доступен просмотр, добавление\nкомментариев — на вкладке «Комментарии».",
                12, color=C["muted"], justify="left").pack(anchor="w", padx=20, pady=(4, 0))
        ctk.CTkFrame(manage, height=16, fg_color="transparent").pack()
        tabs_card = Card(right)
        tabs_card.pack(fill="both", expand=True)
        self.tabs = ctk.CTkTabview(tabs_card, height=380, fg_color="#FFFFFF", segmented_button_selected_color=C["primary"],
                                   segmented_button_selected_hover_color=C["primary_hover"])
        self.tabs.pack(fill="both", expand=True, padx=10, pady=8)
        tm, tc, th = self.tabs.add("Материалы"), self.tabs.add("Комментарии"), self.tabs.add("История")
        self.mat_table = DataTable(tm, [("name", "Наименование", 170, "w"), ("qty", "Кол-во", 70, "e"), ("unit", "Ед.", 60, "center")],
                                   height=5, empty_text="Материалы не добавлены")
        self.mat_table.pack(fill="both", expand=True)
        if self.rights["repair"]:
            row = ctk.CTkFrame(tm, fg_color="transparent")
            row.pack(fill="x", pady=(8, 0))
            self.mat_name = entry(row, "Материал", width=150, height=36)
            self.mat_name.pack(side="left")
            self.mat_qty = entry(row, "Кол-во", width=64, height=36)
            self.mat_qty.pack(side="left", padx=6)
            self.mat_unit = combo(row, UNITS, width=80, height=36)
            self.mat_unit.set("шт")
            self.mat_unit.pack(side="left")
            btn(row, "+", self.add_material, width=40, height=36).pack(side="left", padx=(6, 0))
        self.comments_box = ctk.CTkScrollableFrame(tc, fg_color="transparent", height=230)
        self.comments_box.pack(fill="both", expand=True)
        row = ctk.CTkFrame(tc, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        self.comment_entry = entry(row, "Написать комментарий…", width=230, height=38)
        self.comment_entry.pack(side="left", fill="x", expand=True)
        btn(row, "Отправить", self.add_comment, width=100, height=38).pack(side="left", padx=(8, 0))
        self.hist_table = DataTable(th, [("time", "Когда", 120, "w"), ("user", "Кто", 110, "w"), ("change", "Изменение", 150, "w"),
                                         ("comment", "Комментарий", 150, "w")], height=8, empty_text="История пуста")
        self.hist_table.pack(fill="both", expand=True)

    # --- загрузка данных
    def load(self):
        r = get_request(self.rid)
        if not r:
            messagebox.showerror("Ошибка", "Заявка не найдена.", parent=self)
            self.destroy()
            return
        self.r = r
        self.h_number.configure(text=r["number"])
        self.h_sub.configure(text=f"{r['equipment_name']} · создана {fmt_dt(r['created_at'])} · {r['author_name']}")
        self.p_status.set(r["status"], STATUS_COLORS.get(r["status"], "#64748B"))
        self.p_priority.set("Приоритет: " + r["priority"], PRIORITY_COLORS.get(r["priority"], "#64748B"))
        if is_overdue(r):
            self.p_over.pack(side="left", padx=4)
        else:
            self.p_over.pack_forget()
        values = {"Оборудование": r["equipment_name"], "Инв. номер": r["inventory_number"], "Тип": r["equipment_type"] or "—",
                  "Подразделение": r["department"] or "—", "Местоположение": r["location"] or "—",
                  "Заявитель": r["author_name"], "Исполнитель": r["master_name"] or "не назначен",
                  "Создана": fmt_dt(r["created_at"]), "Срок": fmt_date(r["due_date"]) if r["due_date"] else "не указан",
                  "Закрыта": fmt_dt(r["closed_at"]) if r["closed_at"] else "—"}
        for key, value in values.items():
            self.info[key].configure(text=value)
        self.desc.configure(text=r["description"])
        self.result.configure(state="normal")
        self.result.delete("1.0", "end")
        self.result.insert("1.0", r["repair_result"] or "")
        if not self.rights["repair"]:
            self.result.configure(state="disabled")
        if self.rights["status"]:
            self.status_box.set(r["status"])
        if self.rights["assign"] and r["master_name"]:
            self.master_box.set(r["master_name"])
        self.mat_table.set_rows([(str(i), (m["name"], f"{m['quantity']:g}", m["unit"] or ""), "plain", None)
                                 for i, m in enumerate(get_materials(self.rid))])
        for widget in self.comments_box.winfo_children():
            widget.destroy()
        comments = get_comments(self.rid)
        if not comments:
            lbl(self.comments_box, "Комментариев пока нет", 13, color=C["muted"]).pack(pady=24)
        for c in comments:
            bubble = ctk.CTkFrame(self.comments_box, fg_color="#F1F5F9", corner_radius=10)
            bubble.pack(fill="x", pady=4, padx=2)
            lbl(bubble, f"{c['author_name']} · {fmt_dt(c['created_at'])}", 11, True, C["muted"]).pack(anchor="w", padx=12, pady=(8, 0))
            lbl(bubble, c["text"], 13, anchor="w", justify="left", wraplength=300).pack(anchor="w", padx=12, pady=(2, 8))
        self.hist_table.set_rows([(str(i), (fmt_dt(h["changed_at"]), h["user_name"], f"{h['old_status'] or '—'} → {h['new_status']}",
                                            h["comment"] or ""), "plain", None) for i, h in enumerate(get_history(self.rid))])

    def changed(self, text):
        self.load()
        self.on_change()
        self.app.toast(text)

    # --- действия
    def assign(self):
        name = self.master_box.get().strip()
        if not name:
            return self.app.toast("Укажите исполнителя", "error")
        assign_master(self.rid, self.user, name)
        self.changed("Исполнитель назначен")

    def apply_status(self):
        new = self.status_box.get()
        if new == self.r["status"]:
            return self.app.toast("Статус не изменился", "info")
        if new in ("Выполнена", "Закрыта") and not (self.r["repair_result"] or "").strip():
            if not messagebox.askyesno("Результат не заполнен", "Результат ремонта ещё не указан. Всё равно "
                                       "установить этот статус?", parent=self):
                return
        change_status(self.rid, self.user, new, self.status_comment.get().strip() or "Изменение статуса")
        self.status_comment.delete(0, "end")
        self.changed("Статус обновлён: " + new)

    def save_result(self):
        text = self.result.get("1.0", "end").strip()
        if not text:
            return self.app.toast("Введите результат ремонта", "error")
        save_repair_result(self.rid, text)
        self.changed("Результат ремонта сохранён")

    def add_material(self):
        name = self.mat_name.get().strip()
        try:
            qty = float(self.mat_qty.get().strip().replace(",", "."))
        except ValueError:
            return self.app.toast("Количество должно быть числом", "error")
        if not name or qty <= 0:
            return self.app.toast("Укажите материал и количество больше нуля", "error")
        add_material(self.rid, name, qty, self.mat_unit.get())
        self.mat_name.delete(0, "end")
        self.mat_qty.delete(0, "end")
        self.changed("Материал добавлен")

    def add_comment(self):
        text = self.comment_entry.get().strip()
        if not text:
            return
        add_comment(self.rid, self.user, text)
        self.comment_entry.delete(0, "end")
        self.changed("Комментарий добавлен")


class EquipmentDialog(Dialog):
    def __init__(self, app, equipment_id, on_saved):
        super().__init__(app, "Оборудование", 640, 760)
        self.equipment_id, self.on_saved = equipment_id, on_saved
        card = Card(self)
        card.pack(fill="both", expand=True, padx=20, pady=20)
        self.head(card, "Изменить оборудование" if equipment_id else "Новое оборудование", "Карточка справочника оборудования")
        self.name = self.text_field(card, "НАИМЕНОВАНИЕ", "Например: Принтер HP LaserJet")
        self.inv = self.text_field(card, "ИНВЕНТАРНЫЙ НОМЕР", "Например: INV-002")
        self.model = self.text_field(card, "МОДЕЛЬ", "Например: HP LaserJet Pro")
        self.location = self.text_field(card, "МЕСТОПОЛОЖЕНИЕ", "Например: Кабинет 101")
        self.field(card, "ТИП ОБОРУДОВАНИЯ")
        self.type_box = combo(card, EQUIPMENT_TYPES, width=584)
        self.type_box.pack(padx=28, anchor="w")
        self.field(card, "ПОДРАЗДЕЛЕНИЕ")
        self.dept_box = combo(card, DEPARTMENTS, width=584)
        self.dept_box.pack(padx=28, anchor="w")
        self.footer(card, "Сохранить", self.save)
        current = next((e for e in get_equipment() if e["id"] == equipment_id), None) if equipment_id else None
        if current:
            self.name.insert(0, current["name"])
            self.inv.insert(0, current["inventory_number"])
            self.model.insert(0, current["model"] or "")
            self.location.insert(0, current["location"] or "")
            self.type_box.set(current["equipment_type"] or EQUIPMENT_TYPES[0])
            self.dept_box.set(current["department"] or DEPARTMENTS[0])
        else:
            self.type_box.set(EQUIPMENT_TYPES[0])
            self.dept_box.set(DEPARTMENTS[1])

    def text_field(self, parent, title, placeholder):
        self.field(parent, title)
        widget = entry(parent, placeholder, width=584)
        widget.pack(padx=28, anchor="w")
        return widget

    def save(self):
        name, inv = self.name.get().strip(), self.inv.get().strip()
        if not name or not inv:
            return self.fail("Заполните наименование и инвентарный номер.")
        args = (name, inv, self.model.get().strip(), self.location.get().strip(), self.type_box.get(), self.dept_box.get())
        ok, message = update_equipment(self.equipment_id, *args) if self.equipment_id else add_equipment(*args)
        if not ok:
            return self.fail(message)
        self.destroy()
        self.on_saved(message)


class UserDialog(Dialog):
    def __init__(self, app, user_id, on_saved):
        super().__init__(app, "Пользователь", 600, 700)
        self.user_id, self.on_saved = user_id, on_saved
        card = Card(self)
        card.pack(fill="both", expand=True, padx=20, pady=20)
        self.head(card, "Изменить пользователя" if user_id else "Новый пользователь", "Учётная запись для входа в систему")
        self.field(card, "ФИО")
        self.full = entry(card, "Иванов Иван Иванович", width=544)
        self.full.pack(padx=28, anchor="w")
        self.field(card, "ЛОГИН")
        self.login = entry(card, "ivanov", width=544)
        self.login.pack(padx=28, anchor="w")
        if not user_id:
            self.field(card, "ПАРОЛЬ (НЕ МЕНЕЕ 4 СИМВОЛОВ)")
            self.password = entry(card, "Пароль", width=544, show="•")
            self.password.pack(padx=28, anchor="w")
        self.field(card, "РОЛЬ")
        self.role = combo(card, ROLES, width=544)
        self.role.set("Сотрудник")
        self.role.pack(padx=28, anchor="w")
        self.field(card, "ПОДРАЗДЕЛЕНИЕ")
        self.dept = combo(card, DEPARTMENTS, width=544)
        self.dept.set(DEPARTMENTS[1])
        self.dept.pack(padx=28, anchor="w")
        self.footer(card, "Сохранить", self.save)
        if user_id:
            current = next((u for u in get_users() if u["id"] == user_id), None)
            if current:
                self.full.insert(0, current["full_name"])
                self.login.insert(0, current["username"])
                self.login.configure(state="disabled")
                self.role.set(current["role"])
                self.dept.set(current["department"] or DEPARTMENTS[0])

    def save(self):
        if self.user_id:
            ok, message = update_user(self.user_id, self.full.get(), self.role.get(), self.dept.get())
        else:
            ok, message = add_user(self.full.get(), self.login.get(), self.password.get(), self.role.get(), self.dept.get())
        if not ok:
            return self.fail(message)
        self.destroy()
        self.on_saved(message)


class PasswordDialog(Dialog):
    def __init__(self, app, user_id, name, on_saved):
        super().__init__(app, "Сброс пароля", 520, 340)
        self.user_id, self.on_saved = user_id, on_saved
        card = Card(self)
        card.pack(fill="both", expand=True, padx=20, pady=20)
        self.head(card, "Новый пароль", name)
        self.field(card, "ПАРОЛЬ (НЕ МЕНЕЕ 4 СИМВОЛОВ)")
        self.password = entry(card, "Новый пароль", width=464, show="•")
        self.password.pack(padx=28, anchor="w")
        self.footer(card, "Изменить пароль", self.save)

    def save(self):
        ok, message = reset_password(self.user_id, self.password.get())
        if not ok:
            return self.fail(message)
        self.destroy()
        self.on_saved(message)


# ============================================================ СТРАНИЦЫ

class Page(ctk.CTkFrame):
    def __init__(self, master, app, title, subtitle=""):
        super().__init__(master, fg_color=C["bg"], corner_radius=0)
        self.app = app
        self.grid_columnconfigure(0, weight=1)
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=28, pady=(24, 12))
        head.grid_columnconfigure(0, weight=1)
        box = ctk.CTkFrame(head, fg_color="transparent")
        box.grid(row=0, column=0, sticky="w")
        self.title_lbl = lbl(box, title, 26, True)
        self.title_lbl.pack(anchor="w")
        self.sub_lbl = lbl(box, subtitle, 13, color=C["muted"])
        self.sub_lbl.pack(anchor="w")
        self.actions = ctk.CTkFrame(head, fg_color="transparent")
        self.actions.grid(row=0, column=1, sticky="e")

    def refresh(self):
        pass


STAGE_PROGRESS = {"Новая": 0.1, "Принята в работу": 0.3, "Назначен исполнитель": 0.45, "Ожидание материалов": 0.6,
                  "Выполняется": 0.75, "Выполнена": 1.0, "Закрыта": 1.0, "Отклонена": 1.0}


def checkpoint_stats(rows):
    """Контрольные точки: активные заявки со сроком, отсортированные по дате, и счётчики по группам."""
    today = datetime.now().date()
    active = sorted((r for r in rows if r["due_date"] and r["status"] not in DONE_STATUSES), key=lambda r: r["due_date"])
    left = lambda r: (datetime.strptime(r["due_date"], "%Y-%m-%d").date() - today).days
    overdue = [r for r in active if left(r) < 0]
    today_list = [r for r in active if left(r) == 0]
    week = [r for r in active if 0 < left(r) <= 7]
    return active, overdue, today_list, week, left


class DeadlineCalendar(Card):
    WEEKDAYS = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]

    def __init__(self, master, on_open):
        super().__init__(master)
        self.on_open = on_open
        today = datetime.now().date()
        self.year, self.month, self.selected, self.by_date = today.year, today.month, today, {}
        self.grid_columnconfigure(0, weight=1)
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=20, pady=(16, 6))
        head.grid_columnconfigure(0, weight=1)
        lbl(head, "Календарь сроков", 16, True).grid(row=0, column=0, sticky="w")
        nav = ctk.CTkFrame(head, fg_color="transparent")
        nav.grid(row=0, column=1, sticky="e")
        btn(nav, "‹", lambda: self.shift(-1), "secondary", width=34, height=32).pack(side="left")
        self.month_lbl = lbl(nav, "", 14, True, width=150)
        self.month_lbl.pack(side="left", padx=6)
        btn(nav, "›", lambda: self.shift(1), "secondary", width=34, height=32).pack(side="left")
        btn(nav, "Сегодня", self.go_today, "ghost", width=80, height=32).pack(side="left", padx=(6, 0))
        grid = ctk.CTkFrame(self, fg_color="transparent")
        grid.grid(row=1, column=0, sticky="ew", padx=16)
        for c, name in enumerate(self.WEEKDAYS):
            grid.grid_columnconfigure(c, weight=1, uniform="cal")
            lbl(grid, name, 11, True, C["muted"]).grid(row=0, column=c, pady=(0, 4))
        self.cells = []
        for r in range(6):
            line = []
            for c in range(7):
                cell = ctk.CTkButton(grid, text="", width=46, height=34, corner_radius=8, font=F(12, True),
                                     fg_color="transparent", hover_color=C["primary_soft"], text_color=C["text"])
                cell.grid(row=r + 1, column=c, padx=2, pady=2, sticky="ew")
                line.append(cell)
            self.cells.append(line)
        legend = ctk.CTkFrame(self, fg_color="transparent")
        legend.grid(row=2, column=0, sticky="w", padx=20, pady=(6, 0))
        for color, text in (("#FCA5A5", "просрочено"), (C["primary_soft"], "срок впереди"), ("#BBF7D0", "выполнено"), (C["accent"], "сегодня")):
            ctk.CTkFrame(legend, width=12, height=12, corner_radius=3, fg_color=color).pack(side="left")
            lbl(legend, text, 11, color=C["muted"]).pack(side="left", padx=(4, 14))
        self.detail = ctk.CTkFrame(self, fg_color="transparent")
        self.detail.grid(row=3, column=0, sticky="ew", padx=20, pady=(8, 16))
        self.render()

    def shift(self, step):
        month = self.month - 1 + step
        self.year, self.month = self.year + month // 12, month % 12 + 1
        self.render()

    def go_today(self):
        self.pick(datetime.now().date())

    def pick(self, day):
        self.selected = day
        self.year, self.month = day.year, day.month
        self.render()
        self.show_detail()

    def set_requests(self, rows):
        self.by_date = {}
        for r in rows:
            if r["due_date"]:
                self.by_date.setdefault(r["due_date"], []).append(r)
        self.render()
        self.show_detail()

    def render(self):
        self.month_lbl.configure(text=f"{MONTHS[self.month - 1]} {self.year}")
        today = datetime.now().date()
        today_key = today.strftime("%Y-%m-%d")
        weeks = calendar.Calendar(0).monthdatescalendar(self.year, self.month)
        for r in range(6):
            for c in range(7):
                cell = self.cells[r][c]
                if r >= len(weeks):
                    cell.configure(text="", state="disabled", fg_color="transparent", border_width=0)
                    continue
                day = weeks[r][c]
                key = day.strftime("%Y-%m-%d")
                items = self.by_date.get(key, [])
                active = [x for x in items if x["status"] not in DONE_STATUSES]
                if day == self.selected:
                    fg, tc = C["primary"], "#FFFFFF"
                elif active and key < today_key:
                    fg, tc = "#FEE2E2", "#B91C1C"
                elif active:
                    fg, tc = C["primary_soft"], C["primary"]
                elif items:
                    fg, tc = "#DCFCE7", "#166534"
                else:
                    fg, tc = "transparent", (C["text"] if day.month == self.month else "#B8B2CC")
                cell.configure(text=str(day.day) + (f" · {len(items)}" if len(items) > 1 else ""), state="normal",
                               fg_color=fg, text_color=tc, border_width=2 if day == today else 0,
                               border_color=C["accent"], command=lambda d=day: self.pick(d))

    def show_detail(self):
        for widget in self.detail.winfo_children():
            widget.destroy()
        key = self.selected.strftime("%Y-%m-%d")
        items = self.by_date.get(key, [])
        lbl(self.detail, "Сроки на " + fmt_date(key), 13, True).pack(anchor="w")
        if not items:
            lbl(self.detail, "На эту дату сроков нет", 12, color=C["muted"]).pack(anchor="w", pady=(4, 0))
        for x in items[:4]:
            btn(self.detail, f"{x['number']}   {x['equipment_name']}   ·   {x['status']}", lambda i=x["id"]: self.on_open(i),
                "secondary", width=200, height=32, anchor="w").pack(fill="x", pady=(4, 0))
        if len(items) > 4:
            lbl(self.detail, f"и ещё {len(items) - 4}", 12, color=C["muted"]).pack(anchor="w", pady=(4, 0))


class CheckpointsCard(Card):
    def __init__(self, master, on_open):
        super().__init__(master)
        self.on_open = on_open
        self.grid_columnconfigure(0, weight=1)
        lbl(self, "Контрольные точки", 16, True).grid(row=0, column=0, sticky="w", padx=20, pady=(16, 0))
        lbl(self, "Ближайшие сроки по активным заявкам", 12, color=C["muted"]).grid(row=1, column=0, sticky="w", padx=20, pady=(0, 10))
        chips = ctk.CTkFrame(self, fg_color="transparent")
        chips.grid(row=2, column=0, sticky="w", padx=20)
        self.chip_over, self.chip_today, self.chip_week = Pill(chips), Pill(chips), Pill(chips)
        for chip in (self.chip_over, self.chip_today, self.chip_week):
            chip.pack(side="left", padx=(0, 6))
        self.items = ctk.CTkFrame(self, fg_color="transparent")
        self.items.grid(row=3, column=0, sticky="ew", padx=14, pady=(10, 14))
        self.items.grid_columnconfigure(0, weight=1)

    def set_requests(self, rows):
        active, overdue, today_list, week, left = checkpoint_stats(rows)
        self.chip_over.set(f"Просрочено: {len(overdue)}", C["danger"] if overdue else "#94A3B8")
        self.chip_today.set(f"Сегодня: {len(today_list)}", C["accent"] if today_list else "#94A3B8")
        self.chip_week.set(f"7 дней: {len(week)}", C["primary"] if week else "#94A3B8")
        for widget in self.items.winfo_children():
            widget.destroy()
        if not active:
            lbl(self.items, "Активных заявок со сроком нет", 13, color=C["muted"]).grid(row=0, column=0, pady=20)
            return
        for i, r in enumerate(active[:7]):
            days = left(r)
            if days < 0:
                text, color = f"Просрочено {abs(days)} дн.", C["danger"]
            elif days == 0:
                text, color = "Сегодня", C["accent"]
            elif days == 1:
                text, color = "Завтра", C["accent"]
            else:
                text, color = f"Через {days} дн.", C["primary"]
            row = ctk.CTkFrame(self.items, fg_color="#F8F7FC", corner_radius=10)
            row.grid(row=i, column=0, sticky="ew", pady=3)
            row.grid_columnconfigure(1, weight=1)
            Pill(row, text, color).grid(row=0, column=0, rowspan=2, padx=(10, 8), pady=8)
            lbl(row, r["number"], 13, True).grid(row=0, column=1, sticky="w", pady=(6, 0))
            lbl(row, f"{r['equipment_name']} · {r['status']} · до {fmt_date(r['due_date'])}", 11, color=C["muted"]).grid(row=1, column=1, sticky="w", pady=(0, 6))
            bar = ctk.CTkProgressBar(row, width=70, height=6, corner_radius=3, progress_color=color, fg_color="#E4DFF5")
            bar.set(STAGE_PROGRESS.get(r["status"], 0.1))
            bar.grid(row=0, column=2, rowspan=2, padx=8)
            btn(row, "Открыть", lambda i=r["id"]: self.on_open(i), "ghost", width=76, height=30).grid(row=0, column=3, rowspan=2, padx=(0, 8))


class DashboardPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app, "Обзор", "")
        self.grid_rowconfigure(2, weight=1)
        if can(app.user, "create"):
            btn(self.actions, "+  Новая заявка", app.new_request, "accent", width=170, height=42).pack(side="right")
        kpis = ctk.CTkFrame(self, fg_color="transparent")
        kpis.grid(row=1, column=0, sticky="ew", padx=28, pady=(0, 12))
        self.kpi = {}
        for i, (key, title, color) in enumerate((("all", "Всего заявок", C["primary"]), ("new", "Новые", C["info"]),
                                                  ("work", "В работе", C["accent"]), ("over", "Просрочены", C["danger"]),
                                                  ("done", "Выполнены", C["ok"]))):
            kpis.grid_columnconfigure(i, weight=1, uniform="k")
            self.kpi[key] = KPI(kpis, title, color)
            self.kpi[key].grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0))
        body = ctk.CTkScrollableFrame(self, fg_color="transparent")
        body.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 14))
        body.grid_columnconfigure(0, weight=3, uniform="d")
        body.grid_columnconfigure(1, weight=2, uniform="d")
        self.deadlines = DeadlineCalendar(body, app.open_request)
        self.deadlines.grid(row=0, column=0, sticky="nsew", padx=(10, 8), pady=(0, 12))
        self.points = CheckpointsCard(body, app.open_request)
        self.points.grid(row=0, column=1, sticky="nsew", padx=(8, 10), pady=(0, 12))
        left = Card(body)
        left.grid(row=1, column=0, sticky="nsew", padx=(10, 8), pady=(0, 12))
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)
        lbl(left, "Последние заявки", 16, True).grid(row=0, column=0, sticky="w", padx=20, pady=(16, 8))
        self.recent = DataTable(left, [("number", "Номер", 140, "w"), ("equipment", "Оборудование", 200, "w"),
                                       ("status", "Статус", 150, "w"), ("due", "Срок", 90, "center")],
                                height=8, empty_text="Заявок пока нет", on_open=self.open_selected)
        self.recent.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))
        right = Card(body)
        right.grid(row=1, column=1, sticky="nsew", padx=(8, 10), pady=(0, 12))
        right.grid_columnconfigure(0, weight=1)
        lbl(right, "Заявки по статусам", 16, True).grid(row=0, column=0, sticky="w", padx=20, pady=(16, 8))
        self.bars = BarList(right, 160)
        self.bars.grid(row=1, column=0, sticky="new", padx=20, pady=(0, 16))

    def open_selected(self):
        iid = self.recent.selected()
        if iid:
            self.app.open_request(int(iid))

    def refresh(self):
        user = self.app.user
        hour = datetime.now().hour
        hello = "Доброе утро" if hour < 12 else ("Добрый день" if hour < 18 else "Добрый вечер")
        self.sub_lbl.configure(text=f"{hello}, {user['full_name']}. " + ("Ваши заявки" if user["role"] == "Сотрудник" else "Состояние ремонтной службы"))
        rows = get_requests(user)
        over = [r for r in rows if is_overdue(r)]
        self.kpi["all"].set(len(rows))
        self.kpi["new"].set(sum(r["status"] == "Новая" for r in rows))
        self.kpi["work"].set(sum(r["status"] in ("Принята в работу", "Назначен исполнитель", "Выполняется", "Ожидание материалов") for r in rows))
        self.kpi["over"].set(len(over))
        self.kpi["done"].set(sum(r["status"] in ("Выполнена", "Закрыта") for r in rows))
        self.deadlines.set_requests(rows)
        self.points.set_requests(rows)
        self.recent.set_rows([(str(r["id"]), (r["number"], r["equipment_name"], r["status"], fmt_date(r["due_date"]) if r["due_date"] else "—"),
                               "overdue" if is_overdue(r) else STATUS_TAG[r["status"]], None) for r in rows[:8]])
        self.bars.set([(s, sum(r["status"] == s for r in rows), STATUS_COLORS[s]) for s in STATUSES])


class RequestsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app, "Заявки", "")
        self.grid_rowconfigure(2, weight=1)
        self._after = None
        btn(self.actions, "Обновить", self.refresh, "secondary", width=110, height=42).pack(side="right", padx=(8, 0))
        if can(app.user, "create"):
            btn(self.actions, "+  Новая заявка", app.new_request, "accent", width=170, height=42).pack(side="right")
        bar = Card(self)
        bar.grid(row=1, column=0, sticky="ew", padx=28, pady=(0, 12))
        inner = ctk.CTkFrame(bar, fg_color="transparent")
        inner.pack(fill="x", padx=14, pady=12)
        self.search = entry(inner, "Поиск: номер, оборудование, описание, исполнитель…", width=360)
        self.search.pack(side="left")
        self.search.bind("<KeyRelease>", self.delayed)
        self.status_cb = combo(inner, [ALL_STATUSES] + STATUSES, width=200, command=lambda v: self.refresh())
        self.status_cb.set(ALL_STATUSES)
        self.status_cb.pack(side="left", padx=(10, 0))
        self.prio_cb = combo(inner, [ALL_PRIORITIES] + PRIORITIES, width=170, command=lambda v: self.refresh())
        self.prio_cb.set(ALL_PRIORITIES)
        self.prio_cb.pack(side="left", padx=(10, 0))
        self.over_var = tk.IntVar(value=0)
        ctk.CTkSwitch(inner, text="Только просроченные", variable=self.over_var, command=self.refresh, font=F(13),
                      progress_color=C["primary"]).pack(side="left", padx=(16, 0))
        btn(inner, "Сбросить", self.reset, "ghost", width=90, height=40).pack(side="left", padx=(8, 0))
        self.count = lbl(inner, "", 13, True, C["muted"])
        self.count.pack(side="right")
        card = Card(self)
        card.grid(row=2, column=0, sticky="nsew", padx=28, pady=(0, 12))
        card.grid_rowconfigure(0, weight=1)
        card.grid_columnconfigure(0, weight=1)
        self.table = DataTable(card, [("number", "Номер", 150, "w"), ("equipment", "Оборудование", 230, "w"), ("author", "Заявитель", 160, "w"),
                                      ("master", "Исполнитель", 160, "w"), ("priority", "Приоритет", 100, "center"),
                                      ("status", "Статус", 170, "w"), ("due", "Срок", 110, "center"), ("created", "Создана", 140, "center")],
                               empty_text="Заявки не найдены — измените условия поиска", on_open=self.open_selected,
                               on_context=self.context)
        self.table.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        foot = ctk.CTkFrame(self, fg_color="transparent")
        foot.grid(row=3, column=0, sticky="ew", padx=28, pady=(0, 22))
        btn(foot, "Открыть карточку", self.open_selected, width=170).pack(side="left")
        if can(app.user, "delete_request"):
            btn(foot, "Удалить заявку", self.delete_selected, "danger", width=150).pack(side="left", padx=8)
        lbl(foot, "Двойной щелчок по строке открывает карточку заявки · правая кнопка мыши — меню", 12, color=C["muted"]).pack(side="right")
        self.menu = tk.Menu(self, tearoff=0)
        self.menu.add_command(label="Открыть карточку", command=self.open_selected)
        if can(app.user, "delete_request"):
            self.menu.add_command(label="Удалить заявку", command=self.delete_selected)

    def context(self, event):
        try:
            self.menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.menu.grab_release()

    def delayed(self, event=None):
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(250, self.refresh)

    def reset(self):
        self.search.delete(0, "end")
        self.status_cb.set(ALL_STATUSES)
        self.prio_cb.set(ALL_PRIORITIES)
        self.over_var.set(0)
        self.refresh()

    def refresh(self):
        user = self.app.user
        self.sub_lbl.configure(text="Ваши заявки" if user["role"] == "Сотрудник" else "Все заявки предприятия")
        rows = get_requests(user)
        q = self.search.get().strip().lower()
        status, priority, only_over = self.status_cb.get(), self.prio_cb.get(), bool(self.over_var.get())
        out = []
        for r in rows:
            haystack = " ".join(str(r.get(k) or "") for k in ("number", "equipment_name", "inventory_number", "description",
                                                              "author_name", "master_name")).lower()
            if q and q not in haystack:
                continue
            if status != ALL_STATUSES and r["status"] != status:
                continue
            if priority != ALL_PRIORITIES and r["priority"] != priority:
                continue
            over = is_overdue(r)
            if only_over and not over:
                continue
            due = fmt_date(r["due_date"]) if r["due_date"] else "—"
            out.append((str(r["id"]), (r["number"], f"{r['equipment_name']} ({r['inventory_number']})", r["author_name"],
                                       r["master_name"] or "—", r["priority"], r["status"], ("⚠ " + due) if over else due,
                                       fmt_dt(r["created_at"])),
                        "overdue" if over else STATUS_TAG[r["status"]],
                        (r["number"], r["equipment_name"].lower(), r["author_name"].lower(), (r["master_name"] or "").lower(),
                         PRIORITIES.index(r["priority"]), STATUSES.index(r["status"]), r["due_date"] or "9999", r["created_at"])))
        self.table.set_rows(out)
        self.count.configure(text=f"Показано {len(out)} из {len(rows)}")

    def open_selected(self):
        iid = self.table.selected()
        if not iid:
            return self.app.toast("Выберите заявку в таблице", "info")
        self.app.open_request(int(iid))

    def delete_selected(self):
        iid = self.table.selected()
        if not iid:
            return self.app.toast("Выберите заявку в таблице", "info")
        request = get_request(int(iid))
        if request and messagebox.askyesno("Удаление заявки", f"Удалить заявку {request['number']}?\n\nВместе с ней будут удалены "
                                           "комментарии, материалы и история изменений.", parent=self.app):
            delete_request(int(iid))
            self.app.refresh_all()
            self.app.toast("Заявка удалена")


class EquipmentPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app, "Оборудование", "Справочник оборудования предприятия")
        self.allowed = can(app.user, "equipment")
        if not self.allowed:
            self.grid_rowconfigure(1, weight=1)
            lock = Card(self)
            lock.grid(row=1, column=0, sticky="nsew", padx=28, pady=(0, 28))
            lbl(lock, "Раздел недоступен", 22, True).place(relx=0.5, rely=0.44, anchor="center")
            lbl(lock, "Справочник оборудования доступен диспетчеру и администратору.", 14, color=C["muted"]).place(relx=0.5, rely=0.52, anchor="center")
            return
        self.grid_rowconfigure(2, weight=1)
        btn(self.actions, "+  Добавить оборудование", self.add, width=230, height=42).pack(side="right")
        bar = Card(self)
        bar.grid(row=1, column=0, sticky="ew", padx=28, pady=(0, 12))
        inner = ctk.CTkFrame(bar, fg_color="transparent")
        inner.pack(fill="x", padx=14, pady=12)
        self.search = entry(inner, "Поиск: название, инвентарный номер, модель…", width=360)
        self.search.pack(side="left")
        self.search.bind("<KeyRelease>", lambda e: self.refresh())
        self.type_cb = combo(inner, [ALL_TYPES] + EQUIPMENT_TYPES, width=260, command=lambda v: self.refresh())
        self.type_cb.set(ALL_TYPES)
        self.type_cb.pack(side="left", padx=(10, 0))
        self.count = lbl(inner, "", 13, True, C["muted"])
        self.count.pack(side="right")
        card = Card(self)
        card.grid(row=2, column=0, sticky="nsew", padx=28, pady=(0, 12))
        card.grid_rowconfigure(0, weight=1)
        card.grid_columnconfigure(0, weight=1)
        self.table = DataTable(card, [("name", "Наименование", 220, "w"), ("inv", "Инв. номер", 120, "w"), ("model", "Модель", 160, "w"),
                                      ("location", "Местоположение", 140, "w"), ("type", "Тип", 210, "w"), ("dept", "Подразделение", 170, "w"),
                                      ("count", "Заявок", 70, "center")], empty_text="Оборудование не найдено", on_open=self.edit)
        self.table.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        foot = ctk.CTkFrame(self, fg_color="transparent")
        foot.grid(row=3, column=0, sticky="ew", padx=28, pady=(0, 22))
        btn(foot, "Изменить", self.edit, width=130).pack(side="left")
        btn(foot, "Удалить", self.delete, "danger", width=130).pack(side="left", padx=8)

    def refresh(self):
        if not self.allowed:
            return
        counts = get_equipment_request_counts()
        items = get_equipment()
        q, kind = self.search.get().strip().lower(), self.type_cb.get()
        out = []
        for e in items:
            hay = " ".join(str(e.get(k) or "") for k in ("name", "inventory_number", "model", "location")).lower()
            if (q and q not in hay) or (kind != ALL_TYPES and e["equipment_type"] != kind):
                continue
            n = counts.get(e["id"], 0)
            out.append((str(e["id"]), (e["name"], e["inventory_number"], e["model"] or "—", e["location"] or "—",
                                       e["equipment_type"] or "—", e["department"] or "—", n), "plain",
                        (e["name"].lower(), e["inventory_number"], (e["model"] or "").lower(), (e["location"] or "").lower(),
                         (e["equipment_type"] or "").lower(), (e["department"] or "").lower(), n)))
        self.table.set_rows(out)
        self.count.configure(text=f"Показано {len(out)} из {len(items)}")

    def after_save(self, message):
        self.app.refresh_all()
        self.app.toast(message)

    def add(self):
        EquipmentDialog(self.app, None, self.after_save)

    def edit(self):
        iid = self.table.selected()
        if not iid:
            return self.app.toast("Выберите оборудование в таблице", "info")
        EquipmentDialog(self.app, int(iid), self.after_save)

    def delete(self):
        iid = self.table.selected()
        if not iid:
            return self.app.toast("Выберите оборудование в таблице", "info")
        if not messagebox.askyesno("Подтверждение", "Удалить выбранное оборудование?", parent=self.app):
            return
        ok, message = delete_equipment(int(iid))
        self.app.refresh_all()
        self.app.toast(message, "ok" if ok else "error")


class ReportsPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app, "Отчёты", "Сводка по всем заявкам предприятия")
        self.grid_rowconfigure(1, weight=1)
        btn(self.actions, "Экспорт в Excel", self.export, width=170, height=42).pack(side="right")
        btn(self.actions, "Обновить", self.refresh, "secondary", width=110, height=42).pack(side="right", padx=(0, 8))
        body = ctk.CTkScrollableFrame(self, fg_color="transparent")
        body.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 14))
        for col in range(3):
            body.grid_columnconfigure(col, weight=1, uniform="r")
        self.cards = {}
        for i, (key, title) in enumerate((("status", "По статусам"), ("priority", "По приоритетам"), ("equipment", "Оборудование с наибольшим числом заявок"))):
            card = Card(body)
            card.grid(row=0, column=i, sticky="nsew", padx=10, pady=(0, 14))
            card.grid_columnconfigure(0, weight=1)
            lbl(card, title, 15, True, wraplength=300, justify="left", anchor="w").grid(row=0, column=0, sticky="w", padx=20, pady=(16, 8))
            self.cards[key] = BarList(card, 150)
            self.cards[key].grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 16))
        over = Card(body)
        over.grid(row=1, column=0, columnspan=3, sticky="nsew", padx=10)
        over.grid_columnconfigure(0, weight=1)
        self.over_title = lbl(over, "Просроченные заявки", 15, True)
        self.over_title.grid(row=0, column=0, sticky="w", padx=20, pady=(16, 8))
        self.over_table = DataTable(over, [("number", "Номер", 150, "w"), ("equipment", "Оборудование", 240, "w"), ("status", "Статус", 170, "w"),
                                           ("priority", "Приоритет", 110, "center"), ("master", "Исполнитель", 180, "w"), ("due", "Срок", 110, "center")],
                                    height=6, empty_text="Просроченных заявок нет", on_open=self.open_overdue)
        self.over_table.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 14))

    def open_overdue(self):
        iid = self.over_table.selected()
        if iid:
            self.app.open_request(int(iid))

    def refresh(self):
        status, priority, equipment = get_report_data()
        smap, pmap = {r["status"]: r["total"] for r in status}, {r["priority"]: r["total"] for r in priority}
        self.cards["status"].set([(s, smap.get(s, 0), STATUS_COLORS[s]) for s in STATUSES])
        self.cards["priority"].set([(p, pmap.get(p, 0), PRIORITY_COLORS[p]) for p in PRIORITIES])
        self.cards["equipment"].set([(r["equipment"], r["total"], C["primary"]) for r in equipment[:8]])
        over = get_overdue_requests()
        self.over_title.configure(text=f"Просроченные заявки ({len(over)})")
        self.over_table.set_rows([(str(r["id"]), (r["number"], r["equipment"], r["status"], r["priority"], r["master_name"] or "—",
                                                  fmt_date(r["due_date"])), "overdue", None) for r in over])

    def export(self):
        if not OPENPYXL_AVAILABLE:
            return messagebox.showerror("Экспорт недоступен", "Установите библиотеку openpyxl:\n\npython -m pip install openpyxl", parent=self.app)
        path = filedialog.asksaveasfilename(parent=self.app, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile="otchet_zayavki_" + datetime.now().strftime("%Y%m%d") + ".xlsx")
        if not path:
            return
        try:
            export_report_xlsx(path)
        except OSError as exc:
            return messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{exc}", parent=self.app)
        self.app.toast("Отчёт сохранён в Excel")


class UsersPage(Page):
    def __init__(self, master, app):
        super().__init__(master, app, "Пользователи", "Учётные записи и роли")
        self.grid_rowconfigure(1, weight=1)
        btn(self.actions, "+  Добавить пользователя", self.add, width=230, height=42).pack(side="right")
        card = Card(self)
        card.grid(row=1, column=0, sticky="nsew", padx=28, pady=(0, 12))
        card.grid_rowconfigure(0, weight=1)
        card.grid_columnconfigure(0, weight=1)
        self.table = DataTable(card, [("name", "ФИО", 260, "w"), ("login", "Логин", 140, "w"), ("role", "Роль", 150, "w"),
                                      ("dept", "Подразделение", 220, "w")], empty_text="Пользователей нет", on_open=self.edit)
        self.table.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        foot = ctk.CTkFrame(self, fg_color="transparent")
        foot.grid(row=2, column=0, sticky="ew", padx=28, pady=(0, 22))
        btn(foot, "Изменить", self.edit, width=120).pack(side="left")
        btn(foot, "Сбросить пароль", self.password, "secondary", width=170).pack(side="left", padx=8)
        btn(foot, "Удалить", self.delete, "danger", width=120).pack(side="left")

    def refresh(self):
        self.table.set_rows([(str(u["id"]), (u["full_name"], u["username"], u["role"], u["department"] or "—"), "plain",
                              (u["full_name"].lower(), u["username"], u["role"], (u["department"] or "").lower())) for u in get_users()])

    def after_save(self, message):
        self.app.refresh_all()
        self.app.toast(message)

    def selected(self):
        iid = self.table.selected()
        if not iid:
            self.app.toast("Выберите пользователя в таблице", "info")
        return int(iid) if iid else None

    def add(self):
        UserDialog(self.app, None, self.after_save)

    def edit(self):
        uid = self.selected()
        if uid:
            UserDialog(self.app, uid, self.after_save)

    def password(self):
        uid = self.selected()
        if uid:
            name = next((u["full_name"] for u in get_users() if u["id"] == uid), "")
            PasswordDialog(self.app, uid, name, self.after_save)

    def delete(self):
        uid = self.selected()
        if uid and messagebox.askyesno("Подтверждение", "Удалить выбранного пользователя?", parent=self.app):
            ok, message = delete_user(uid, self.app.user)
            self.app.refresh_all()
            self.app.toast(message, "ok" if ok else "error")


# ============================================================ ОКНА ПРИЛОЖЕНИЯ

class LoginView(ctk.CTkFrame):
    def __init__(self, app):
        super().__init__(app, fg_color=C["card"], corner_radius=0)
        self.app = app
        self.grid_columnconfigure(0, weight=5, uniform="l")
        self.grid_columnconfigure(1, weight=6, uniform="l")
        self.grid_rowconfigure(0, weight=1)
        left = ctk.CTkFrame(self, fg_color=C["sidebar"], corner_radius=0)
        left.grid(row=0, column=0, sticky="nsew")
        box = ctk.CTkFrame(left, fg_color="transparent")
        box.place(relx=0.5, rely=0.5, anchor="center")
        brand_logo(box, 130, C["sidebar"]).pack(anchor="w")
        lbl(box, APP_NAME, 36, True, "#FFFFFF").pack(anchor="w", pady=(24, 4))
        lbl(box, "Учёт заявок на ремонт оборудования,\nисполнителей и материалов в одном окне", 15, color="#C4B5FD", justify="left").pack(anchor="w")
        for text in ("Регистрация заявок с автоматической нумерацией", "Статусы, история изменений и контроль сроков",
                     "Справочник оборудования и учёт материалов", "Отчёты и выгрузка в Excel"):
            lbl(box, "✓   " + text, 14, color="#DDD6FE").pack(anchor="w", pady=(14, 0))
        lbl(left, COMPANY, 12, color="#A78BFA").place(relx=0.5, rely=0.95, anchor="center")
        right = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=0)
        right.grid(row=0, column=1, sticky="nsew")
        form = ctk.CTkFrame(right, fg_color="transparent", width=420)
        form.place(relx=0.5, rely=0.5, anchor="center")
        lbl(form, "Вход в систему", 30, True).pack(anchor="w")
        lbl(form, "Введите логин и пароль, чтобы продолжить", 14, color=C["muted"]).pack(anchor="w", pady=(4, 26))
        lbl(form, "ЛОГИН", 11, True, C["muted"]).pack(anchor="w", pady=(0, 4))
        self.username = entry(form, "Ваш логин", width=420, height=46)
        self.username.pack()
        lbl(form, "ПАРОЛЬ", 11, True, C["muted"]).pack(anchor="w", pady=(16, 4))
        self.password = entry(form, "Ваш пароль", width=420, height=46, show="•")
        self.password.pack()
        self.show_var = tk.IntVar(value=0)
        ctk.CTkCheckBox(form, text="Показать пароль", variable=self.show_var, command=self.toggle, font=F(13),
                        fg_color=C["primary"], hover_color=C["primary_hover"]).pack(anchor="w", pady=(12, 0))
        self.error = lbl(form, "", 13, True, C["danger"])
        self.error.pack(anchor="w", pady=(10, 0))
        btn(form, "Войти", self.login, width=420, height=48).pack(pady=(10, 0))
        lbl(form, "Администратор по умолчанию: qaz / wsx", 12, color=C["muted"]).pack(pady=(18, 0))
        for widget in (self.username, self.password):
            widget.bind("<Return>", lambda e: self.login())
        self.after(250, self.username.focus)

    def toggle(self):
        self.password.configure(show="" if self.show_var.get() else "•")

    def login(self):
        user = authenticate(self.username.get().strip(), self.password.get())
        if not user:
            self.error.configure(text="Неверный логин или пароль")
            self.password.delete(0, "end")
            return
        self.app.login_ok(user)


class MainView(ctk.CTkFrame):
    NAV = (("dashboard", "Обзор"), ("requests", "Заявки"), ("equipment", "Оборудование"), ("reports", "Отчёты"), ("users", "Пользователи"))

    def __init__(self, app):
        super().__init__(app, fg_color=C["bg"], corner_radius=0)
        self.app, self.user = app, app.user
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.build_sidebar()
        self.content = ctk.CTkFrame(self, fg_color=C["bg"], corner_radius=0)
        self.content.grid(row=0, column=1, sticky="nsew")
        self.content.grid_rowconfigure(0, weight=1)
        self.content.grid_columnconfigure(0, weight=1)
        self.pages = {"dashboard": DashboardPage(self.content, app), "requests": RequestsPage(self.content, app),
                      "equipment": EquipmentPage(self.content, app), "reports": ReportsPage(self.content, app)}
        if can(self.user, "users"):
            self.pages["users"] = UsersPage(self.content, app)
        for page in self.pages.values():
            page.grid(row=0, column=0, sticky="nsew")
        self.show("dashboard")

    def build_sidebar(self):
        side = ctk.CTkFrame(self, width=290, fg_color=C["sidebar"], corner_radius=0)
        side.grid(row=0, column=0, sticky="nsew")
        side.pack_propagate(False)
        head = ctk.CTkFrame(side, fg_color="transparent")
        head.pack(fill="x", padx=16, pady=(26, 22))
        brand_logo(head, 56, C["sidebar"]).pack(side="left")
        title = ctk.CTkFrame(head, fg_color="transparent")
        title.pack(side="left", padx=10)
        lbl(title, APP_NAME, 16, True, "#FFFFFF").pack(anchor="w")
        lbl(title, "АИС · заявки на ремонт", 11, color="#C4B5FD").pack(anchor="w")
        self.nav = {}
        for key, text in self.NAV:
            if key == "users" and not can(self.user, "users"):
                continue
            button = ctk.CTkButton(side, text="    " + text, anchor="w", height=46, corner_radius=10, font=F(14, True),
                                   fg_color="transparent", hover_color=C["sidebar_hover"], text_color=C["sidebar_text"],
                                   command=lambda k=key: self.show(k))
            button.pack(fill="x", padx=14, pady=3)
            self.nav[key] = button
        ctk.CTkFrame(side, fg_color="transparent").pack(fill="both", expand=True)
        card = ctk.CTkFrame(side, fg_color=C["sidebar_hover"], corner_radius=12)
        card.pack(fill="x", padx=14, pady=(0, 10))
        avatar = ctk.CTkFrame(card, width=42, height=42, corner_radius=21, fg_color=C["accent"])
        avatar.pack(side="left", padx=(12, 10), pady=12)
        avatar.pack_propagate(False)
        lbl(avatar, initials(self.user["full_name"]), 14, True, "#FFFFFF").place(relx=0.5, rely=0.5, anchor="center")
        info = ctk.CTkFrame(card, fg_color="transparent")
        info.pack(side="left", fill="x", expand=True)
        lbl(info, self.user["full_name"], 13, True, "#FFFFFF", anchor="w", wraplength=140, justify="left").pack(anchor="w")
        lbl(info, self.user["role"], 11, color="#C4B5FD").pack(anchor="w")
        btn(side, "Выйти", self.app.logout, "ghost", width=262, height=40, text_color="#DDD6FE", hover_color=C["sidebar_hover"]).pack(padx=14, pady=(0, 18))

    def show(self, key):
        for name, button in self.nav.items():
            active = name == key
            button.configure(fg_color=C["accent"] if active else "transparent", text_color="#FFFFFF" if active else C["sidebar_text"])
        self.pages[key].tkraise()
        self.pages[key].refresh()

    def refresh_all(self):
        for page in self.pages.values():
            page.refresh()


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} — {COMPANY}")
        self.geometry("1360x820")
        self.minsize(1180, 720)
        self.configure(fg_color=C["bg"])
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        setup_styles(self)
        self.user, self.view = None, None
        self.bind_all("<Control-KeyPress>", self.hotkey)
        self.after(400, self.set_icon)
        self.go_fullscreen()
        self.show_login()

    def set_icon(self):
        try:
            path = Path(tempfile.gettempdir()) / "repair_app_logo.ico"
            make_logo(256).save(path, format="ICO", sizes=[(256, 256), (64, 64), (32, 32), (16, 16)])
            self.iconbitmap(str(path))
        except Exception:
            try:
                from PIL import ImageTk
                self._icon = ImageTk.PhotoImage(make_logo(64))
                self.iconphoto(True, self._icon)
            except Exception:
                pass

    def hotkey(self, event):
        """Ctrl+Z/Y, C/V/X/A работают и при русской раскладке; в полях ввода есть отмена и повтор."""
        names = {"cyrillic_ya": "z", "cyrillic_es": "c", "cyrillic_em": "v", "cyrillic_che": "x", "cyrillic_ef": "a", "cyrillic_en": "y"}
        keysym = (event.keysym or "").lower()
        key = names.get(keysym) or (keysym if keysym in ("z", "c", "v", "x", "a", "y") else None)
        if key is None and sys.platform == "win32":
            key = {90: "z", 67: "c", 86: "v", 88: "x", 65: "a", 89: "y"}.get(event.keycode)
        if key is None:
            return None
        latin = keysym in ("z", "c", "v", "x", "a", "y")
        widget, kind = event.widget, event.widget.winfo_class()
        if kind not in ("Entry", "Text"):
            return None
        redo = key == "y" or (key == "z" and bool(event.state & 1))
        if key in ("z", "y"):
            if kind == "Entry":
                owner = widget
                while owner is not None and not hasattr(owner, "undo"):
                    owner = getattr(owner, "master", None)
                if owner is not None:
                    owner.redo() if redo else owner.undo()
                    return "break"
                return None
            if latin:
                return None
            try:
                widget.edit_redo() if redo else widget.edit_undo()
            except tk.TclError:
                pass
            return "break"
        if latin:
            return None
        if key == "a":
            if kind == "Entry":
                widget.select_range(0, "end")
                widget.icursor("end")
            else:
                widget.tag_add("sel", "1.0", "end")
        else:
            widget.event_generate({"c": "<<Copy>>", "v": "<<Paste>>", "x": "<<Cut>>"}[key])
        return "break"

    def go_fullscreen(self):
        try:
            self.state("zoomed")
        except tk.TclError:
            try:
                self.attributes("-zoomed", True)
            except tk.TclError:
                self.geometry(f"{self.winfo_screenwidth()}x{self.winfo_screenheight()}+0+0")

    def swap(self, view):
        if self.view is not None:
            self.view.destroy()
        self.view = view
        self.view.grid(row=0, column=0, sticky="nsew")

    def show_login(self):
        self.user = None
        self.unbind("<F5>")
        self.unbind("<Control-n>")
        self.swap(LoginView(self))

    def login_ok(self, user):
        self.user = user
        self.swap(MainView(self))
        self.bind("<F5>", lambda e: self.refresh_all())
        if can(user, "create"):
            self.bind("<Control-n>", lambda e: self.new_request())

    def logout(self):
        if messagebox.askyesno("Выход", "Выйти из учётной записи?", parent=self):
            self.show_login()

    def refresh_all(self):
        if isinstance(self.view, MainView):
            self.view.refresh_all()

    def new_request(self):
        CreateRequestDialog(self, self.request_created)

    def request_created(self, number):
        self.refresh_all()
        self.toast("Заявка создана: " + number)

    def open_request(self, request_id):
        RequestDialog(self, request_id, self.refresh_all)

    def toast(self, text, kind="ok"):
        color = {"ok": C["ok"], "error": C["danger"], "info": C["primary"]}.get(kind, C["ok"])
        label = ctk.CTkLabel(self, text="   " + text + "   ", fg_color=color, text_color="#FFFFFF", corner_radius=10,
                             font=F(13, True), height=44)
        label.place(relx=1.0, rely=1.0, x=-28, y=-28, anchor="se")
        label.lift()

        def remove():
            try:
                label.destroy()
            except tk.TclError:
                pass
        self.after(3200, remove)


if __name__ == "__main__":
    init_database()
    App().mainloop()
