import sqlite3
import uuid
from datetime import datetime
from pathlib import Path

import bcrypt


DB_PATH = Path(__file__).with_name("inventory.db")


def connect():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.create_function("CASEFOLD", 1, lambda value: str(value or "").casefold())
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA busy_timeout = 5000")
    return conn


def now():
    return datetime.utcnow().isoformat(timespec="seconds")


def init_db(admin_login="admin", admin_password="Admin123!", admin_name="Материально ответственное лицо"):
    conn = connect()
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS users (
            id TEXT PRIMARY KEY,
            full_name TEXT NOT NULL,
            login TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL,
            is_active INTEGER NOT NULL DEFAULT 1,
            temporary_password INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS rooms (
            id TEXT PRIMARY KEY,
            number TEXT UNIQUE NOT NULL,
            name TEXT NOT NULL,
            qr_payload TEXT,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS assets (
            id TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            category TEXT NOT NULL,
            source_sequence INTEGER,
            source_status TEXT,
            review_flag TEXT NOT NULL DEFAULT 'Без отметки',
            inventory_number TEXT,
            current_room_id TEXT,
            status TEXT NOT NULL,
            note TEXT,
            unit TEXT,
            price REAL,
            actual_quantity REAL NOT NULL DEFAULT 1,
            actual_amount REAL NOT NULL DEFAULT 0,
            account_number TEXT,
            accounting_quantity REAL NOT NULL DEFAULT 1,
            book_value REAL,
            target_function TEXT,
            shortage_quantity REAL NOT NULL DEFAULT 0,
            shortage_amount REAL NOT NULL DEFAULT 0,
            surplus_quantity REAL NOT NULL DEFAULT 0,
            surplus_amount REAL NOT NULL DEFAULT 0,
            nonconforming_quantity REAL NOT NULL DEFAULT 0,
            nonconforming_amount REAL NOT NULL DEFAULT 0,
            qr_payload TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(current_room_id) REFERENCES rooms(id)
        );
        CREATE TABLE IF NOT EXISTS movement_history (
            id TEXT PRIMARY KEY,
            asset_id TEXT NOT NULL,
            from_room_id TEXT,
            to_room_id TEXT,
            moved_at TEXT NOT NULL,
            moved_by_user_id TEXT NOT NULL,
            FOREIGN KEY(asset_id) REFERENCES assets(id),
            FOREIGN KEY(from_room_id) REFERENCES rooms(id),
            FOREIGN KEY(to_room_id) REFERENCES rooms(id),
            FOREIGN KEY(moved_by_user_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS audit_log (
            id TEXT PRIMARY KEY,
            operation TEXT NOT NULL,
            object_type TEXT NOT NULL,
            object_id TEXT,
            old_value TEXT,
            new_value TEXT,
            user_id TEXT,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS login_attempts (
            login TEXT PRIMARY KEY,
            failed INTEGER NOT NULL DEFAULT 0,
            blocked_until TEXT
        );
        CREATE TABLE IF NOT EXISTS web_sessions (
            token TEXT PRIMARY KEY,
            user_id TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );
        """
    )
    asset_columns = {row["name"] for row in conn.execute("PRAGMA table_info(assets)")}
    migrations = (
        ("review_flag", "TEXT NOT NULL DEFAULT 'Без отметки'"),
        ("source_sequence", "INTEGER"),
        ("source_status", "TEXT"),
        ("actual_quantity", "REAL NOT NULL DEFAULT 1"),
        ("actual_amount", "REAL NOT NULL DEFAULT 0"),
        ("accounting_quantity", "REAL NOT NULL DEFAULT 1"),
        ("shortage_quantity", "REAL NOT NULL DEFAULT 0"),
        ("shortage_amount", "REAL NOT NULL DEFAULT 0"),
        ("surplus_quantity", "REAL NOT NULL DEFAULT 0"),
        ("surplus_amount", "REAL NOT NULL DEFAULT 0"),
        ("nonconforming_quantity", "REAL NOT NULL DEFAULT 0"),
        ("nonconforming_amount", "REAL NOT NULL DEFAULT 0"),
    )
    for column, definition in migrations:
        if column not in asset_columns:
            conn.execute(f"ALTER TABLE assets ADD COLUMN {column} {definition}")
            if column == "actual_amount":
                conn.execute(
                    "UPDATE assets SET actual_amount=COALESCE(price,0)*COALESCE(actual_quantity,1)"
                )
    existing = conn.execute("SELECT id FROM users WHERE login=?", (admin_login,)).fetchone()
    if not existing:
        conn.execute(
            "INSERT INTO users(id,full_name,login,password_hash,role,is_active,temporary_password,created_at) "
            "VALUES(?,?,?,?,?,?,?,?)",
            (
                str(uuid.uuid4()),
                admin_name,
                admin_login,
                bcrypt.hashpw(admin_password.encode(), bcrypt.gensalt()).decode(),
                "Администратор",
                1,
                0,
                now(),
            ),
        )
    conn.commit()
    conn.close()
