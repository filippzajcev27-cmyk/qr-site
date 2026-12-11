import os
import secrets
import sqlite3
import uuid
import math
from datetime import datetime, timedelta
from pathlib import Path

import bcrypt
from flask import Flask, jsonify, render_template, request, send_file, session

from database import connect, init_db, now
from excel_service import export_full_registry, import_accounting_excel
from qr_service import make_qr, make_qr_pdf
from security import decrypt_payload, encrypt_payload


UPLOAD_DIR = Path(__file__).with_name("uploads")
UPLOAD_DIR.mkdir(exist_ok=True)

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "development-secret-change-me")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

init_db(os.getenv("ADMIN_LOGIN", "admin"), os.getenv("ADMIN_PASSWORD", "Admin123!"))

REVIEW_FLAGS = ("Без отметки", "Есть недочёт", "Всё гуд")

INVENTORY_NUMERIC_FIELDS = {
    "price": "Цена",
    "actual_quantity": "Фактическое количество",
    "actual_amount": "Фактическая сумма",
    "accounting_quantity": "Количество по бухучёту",
    "book_value": "Балансовая стоимость",
    "shortage_quantity": "Недостача, количество",
    "shortage_amount": "Недостача, сумма",
    "surplus_quantity": "Излишки, количество",
    "surplus_amount": "Излишки, сумма",
    "nonconforming_quantity": "Несоответствие, количество",
    "nonconforming_amount": "Несоответствие, сумма",
}


def parse_nonnegative_number(value, label, default=0):
    if value is None or value == "":
        return default
    if isinstance(value, bool):
        raise ValueError(f"Поле «{label}» должно быть числом не меньше нуля")
    try:
        normalized = str(value).strip().replace("\u00a0", "").replace(" ", "")
        if "," in normalized and "." in normalized:
            if normalized.rfind(",") > normalized.rfind("."):
                normalized = normalized.replace(".", "").replace(",", ".")
            else:
                normalized = normalized.replace(",", "")
        else:
            normalized = normalized.replace(",", ".")
        number = float(normalized)
    except (TypeError, ValueError):
        raise ValueError(f"Поле «{label}» должно быть числом не меньше нуля")
    if not math.isfinite(number) or number < 0:
        raise ValueError(f"Поле «{label}» должно быть числом не меньше нуля")
    return number


def current_user():
    user_id = session.get("user_id")
    if not user_id:
        return None
    conn = connect()
    user = conn.execute("SELECT * FROM users WHERE id=? AND is_active=1", (user_id,)).fetchone()
    conn.close()
    return user


@app.before_request
def enforce_temporary_password_change():
    if request.endpoint in {"index", "login", "logout", "password", "me", "manifest", "static"}:
        return None
    user = current_user()
    if user and user["temporary_password"]:
        return jsonify(error="Перед продолжением смените временный пароль"), 403
    return None


def require_role(*roles):
    user = current_user()
    if not user or user["role"] not in roles:
        return None
    return user


def audit(conn, operation, object_type, object_id, old, new, user_id):
    conn.execute(
        "INSERT INTO audit_log(id,operation,object_type,object_id,old_value,new_value,user_id,created_at)"
        " VALUES(?,?,?,?,?,?,?,?)",
        (str(uuid.uuid4()), operation, object_type, str(object_id), old, new, user_id, now()),
    )


@app.route("/")
def index():
    return render_template("index.html", user=current_user())


@app.post("/api/login")
def login():
    data = request.get_json(silent=True) or request.form
    login_name = (data.get("login") or "").strip()
    password = data.get("password") or ""
    conn = connect()
    attempt = conn.execute("SELECT * FROM login_attempts WHERE login=?", (login_name,)).fetchone()
    if attempt and attempt["blocked_until"]:
        try:
            if datetime.fromisoformat(attempt["blocked_until"]) > datetime.utcnow():
                conn.close()
                return jsonify(error="Аккаунт временно заблокирован на 15 минут"), 423
        except ValueError:
            pass
    user = conn.execute("SELECT * FROM users WHERE login=? AND is_active=1", (login_name,)).fetchone()
    if not user or not bcrypt.checkpw(password.encode(), user["password_hash"].encode()):
        failed = (attempt["failed"] if attempt else 0) + 1
        blocked_until = (datetime.utcnow() + timedelta(minutes=15)).isoformat(timespec="seconds") if failed >= 5 else None
        conn.execute(
            "INSERT INTO login_attempts(login,failed,blocked_until) VALUES(?,?,?) "
            "ON CONFLICT(login) DO UPDATE SET failed=excluded.failed,blocked_until=excluded.blocked_until",
            (login_name, failed, blocked_until),
        )
        conn.commit()
        conn.close()
        return jsonify(error="Неверный логин или пароль"), 401
    conn.execute("DELETE FROM login_attempts WHERE login=?", (login_name,))
    conn.commit()
    conn.close()
    session.clear()
    session["user_id"] = user["id"]
    session["csrf"] = secrets.token_urlsafe(24)
    return jsonify(
        id=user["id"],
        full_name=user["full_name"],
        role=user["role"],
        temporary_password=bool(user["temporary_password"]),
    )


@app.post("/api/logout")
def logout():
    session.clear()
    return jsonify(ok=True)


@app.post("/api/password")
def password():
    user = current_user()
    if not user:
        return jsonify(error="Требуется авторизация"), 401
    password_value = (request.get_json(silent=True) or {}).get("password", "")
    if not isinstance(password_value, str) or len(password_value) < 8:
        return jsonify(error="Пароль должен содержать минимум 8 символов"), 400
    conn = connect()
    conn.execute(
        "UPDATE users SET password_hash=?,temporary_password=0 WHERE id=?",
        (bcrypt.hashpw(password_value.encode(), bcrypt.gensalt()).decode(), user["id"]),
    )
    audit(conn, "Смена пароля", "Пользователь", user["id"], None, "Изменён", user["id"])
    conn.commit()
    conn.close()
    return jsonify(ok=True)


@app.get("/api/me")
def me():
    user = current_user()
    if not user:
        return jsonify(error="Требуется авторизация"), 401
    return jsonify(full_name=user["full_name"], role=user["role"], temporary_password=bool(user["temporary_password"]))


@app.get("/manifest.webmanifest")
def manifest():
    return jsonify({
        "name": "Инвентарь+",
        "short_name": "Инвентарь",
        "start_url": "/",
        "display": "standalone",
        "background_color": "#f4f6f8",
        "theme_color": "#1f4e78",
    })


@app.get("/api/rooms")
def rooms():
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    conn = connect()
    rows = conn.execute("SELECT r.*,COUNT(a.id) asset_count FROM rooms r "
                        "LEFT JOIN assets a ON a.current_room_id=r.id GROUP BY r.id ORDER BY r.number").fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.post("/api/rooms")
def create_room():
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    data = request.get_json(silent=True) or {}
    number, name = (data.get("number") or "").strip(), (data.get("name") or "").strip()
    if not number or not name:
        return jsonify(error="Номер и название обязательны"), 400
    conn = connect()
    room_id = str(uuid.uuid4())
    payload = encrypt_payload("room", room_id)
    try:
        conn.execute("INSERT INTO rooms(id,number,name,qr_payload,created_at) VALUES(?,?,?,?,?)",
                     (room_id, number, name, payload, now()))
        audit(conn, "Создание аудитории", "Аудитория", room_id, None, name, user["id"])
        conn.commit()
    except sqlite3.IntegrityError:
        conn.rollback()
        conn.close()
        return jsonify(error="Аудитория с таким номером уже существует"), 400
    conn.close()
    make_qr(payload, name, "Аудитория", room_id)
    return jsonify(id=room_id, number=number, name=name, qr_url=f"/qrcodes/{room_id}.png")


@app.get("/qrcodes/<object_id>.png")
def qr_image(object_id):
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    path = Path(__file__).with_name("qrcodes") / f"{object_id}.png"
    if not path.exists():
        return jsonify(error="QR-код не найден"), 404
    return send_file(path, mimetype="image/png")


@app.get("/qrcodes/<object_id>.pdf")
def qr_pdf(object_id):
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    conn = connect()
    asset = conn.execute("SELECT name,qr_payload FROM assets WHERE id=?", (object_id,)).fetchone()
    if not asset:
        room = conn.execute("SELECT name,qr_payload FROM rooms WHERE id=?", (object_id,)).fetchone()
        conn.close()
        if not room:
            return jsonify(error="QR-код не найден"), 404
        payload, label, kind = room["qr_payload"], room["name"], "Аудитория"
    else:
        conn.close()
        payload, label, kind = asset["qr_payload"], asset["name"], "Предмет"
    path = make_qr_pdf(payload, label, kind, object_id)
    return send_file(path, mimetype="application/pdf", as_attachment=True,
                     download_name=f"{kind}_{object_id}.pdf")


@app.patch("/api/rooms/<room_id>")
def edit_room(room_id):
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    data = request.get_json(silent=True) or {}
    conn = connect()
    room = conn.execute("SELECT * FROM rooms WHERE id=?", (room_id,)).fetchone()
    if not room:
        conn.close()
        return jsonify(error="Аудитория не найдена"), 404
    updates = {}
    for field in ("number", "name"):
        if field in data:
            value = (data[field] or "").strip()
            if not value:
                conn.close()
                return jsonify(error="Номер и название обязательны"), 400
            if value != room[field]:
                updates[field] = value
    try:
        for field, value in updates.items():
            conn.execute(f"UPDATE rooms SET {field}=? WHERE id=?", (value, room_id))
            audit(conn, "Редактирование аудитории", "Аудитория", room_id,
                  str(room[field]), value, user["id"])
        conn.commit()
    except sqlite3.IntegrityError:
        conn.rollback()
        conn.close()
        return jsonify(error="Аудитория с таким номером уже существует"), 400
    conn.close()
    if "name" in updates:
        make_qr(room["qr_payload"], updates["name"], "Аудитория", room_id)
    return jsonify(ok=True)


@app.get("/api/assets")
def assets():
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    status = request.args.get("status")
    category = request.args.get("category")
    room = request.args.get("room")
    search = (request.args.get("search") or "").strip()
    clauses, params = [], []
    review_flag = request.args.get("review_flag")
    if review_flag:
        clauses.append("a.review_flag=?")
        params.append(review_flag)
    if status:
        clauses.append("a.status=?"); params.append(status)
    if category:
        clauses.append("a.category=?"); params.append(category)
    if room:
        clauses.append("r.number=?"); params.append(room)
    if search:
        clauses.append(
            "(CASEFOLD(a.name) LIKE ? OR CASEFOLD(a.inventory_number) LIKE ? "
            "OR CASEFOLD(r.number) LIKE ?)"
        )
        params += [f"%{search.casefold()}%"] * 3
    sql = ("SELECT a.*,r.number room_number FROM assets a LEFT JOIN rooms r ON r.id=a.current_room_id")
    if clauses:
        sql += " WHERE " + " AND ".join(clauses)
    sql += " ORDER BY a.created_at DESC"
    conn = connect()
    rows = conn.execute(sql, params).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.get("/api/assets/suggestions")
def asset_suggestions():
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    search = (request.args.get("q") or "").strip().casefold()
    if len(search) < 2:
        return jsonify([])

    conn = connect()
    rows = conn.execute(
        "SELECT a.name,a.inventory_number,r.number room_number FROM assets a "
        "LEFT JOIN rooms r ON r.id=a.current_room_id ORDER BY a.created_at DESC"
    ).fetchall()
    conn.close()

    suggestions = {}
    for row in rows:
        for value in (row["name"], row["inventory_number"], row["room_number"]):
            if not value:
                continue
            text = str(value).strip()
            normalized = text.casefold()
            if search not in normalized:
                continue
            priority = 0 if normalized.startswith(search) else 1
            suggestions[text] = min(priority, suggestions.get(text, priority))
    return jsonify(
        [
            value
            for value, _ in sorted(
                suggestions.items(), key=lambda item: (item[1], item[0].casefold())
            )[:8]
        ]
    )


@app.post("/api/assets")
def create_asset():
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    data = request.get_json(silent=True) or {}
    name = (data.get("name") or "").strip()
    room_id = data.get("current_room_id") or None
    if not name:
        return jsonify(error="Название обязательно"), 400
    review_flag = data.get("review_flag", REVIEW_FLAGS[0])
    if review_flag not in REVIEW_FLAGS:
        return jsonify(error="Неизвестная отметка"), 400
    category = data.get("category") or "прочее"
    status = data.get("status") or "В наличии"
    if not room_id and status != "Ожидает распределения":
        return jsonify(error="Выберите аудиторию"), 400
    conn = connect()
    if room_id and not conn.execute("SELECT id FROM rooms WHERE id=?", (room_id,)).fetchone():
        conn.close()
        return jsonify(error="Аудитория не найдена"), 404
    try:
        numeric = {
            field: parse_nonnegative_number(data.get(field), label, 0)
            for field, label in INVENTORY_NUMERIC_FIELDS.items()
        }
        numeric["actual_quantity"] = parse_nonnegative_number(
            data.get("actual_quantity"), INVENTORY_NUMERIC_FIELDS["actual_quantity"], 1
        )
        numeric["accounting_quantity"] = parse_nonnegative_number(
            data.get("accounting_quantity"), INVENTORY_NUMERIC_FIELDS["accounting_quantity"], 1
        )
        if data.get("actual_amount") in (None, ""):
            numeric["actual_amount"] = numeric["price"] * numeric["actual_quantity"]
        if data.get("book_value") in (None, ""):
            numeric["book_value"] = numeric["price"] * numeric["accounting_quantity"]
    except ValueError as exc:
        conn.close()
        return jsonify(error=str(exc)), 400
    asset_id = str(uuid.uuid4())
    payload = encrypt_payload("asset", asset_id)
    conn.execute(
        "INSERT INTO assets(id,name,category,inventory_number,current_room_id,status,review_flag,note,unit,price,"
        "actual_quantity,actual_amount,account_number,accounting_quantity,book_value,target_function,"
        "shortage_quantity,shortage_amount,surplus_quantity,surplus_amount,nonconforming_quantity,"
        "nonconforming_amount,qr_payload,created_at) "
        "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (asset_id, name, category, data.get("inventory_number") or None,
         room_id, status, review_flag, data.get("note"), data.get("unit") or "шт.", numeric["price"],
         numeric["actual_quantity"], numeric["actual_amount"], data.get("account_number") or None,
         numeric["accounting_quantity"], numeric["book_value"], data.get("target_function"),
         numeric["shortage_quantity"], numeric["shortage_amount"], numeric["surplus_quantity"],
         numeric["surplus_amount"], numeric["nonconforming_quantity"], numeric["nonconforming_amount"],
         payload, now()),
    )
    audit(conn, "Создание предмета", "Предмет", asset_id, None, name, user["id"])
    conn.commit()
    conn.close()
    qr_path = make_qr(payload, name, "Предмет", asset_id)
    return jsonify(id=asset_id, qr_url=f"/qrcodes/{asset_id}.png")


@app.patch("/api/assets/<asset_id>")
def edit_asset(asset_id):
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    data = request.get_json(silent=True) or {}
    if "review_flag" in data and data["review_flag"] not in REVIEW_FLAGS:
        return jsonify(error="Неизвестная отметка"), 400
    allowed = (
        "review_flag",
        "name", "category", "inventory_number", "current_room_id", "status", "note", "unit",
        "price", "actual_quantity", "actual_amount", "account_number", "accounting_quantity",
        "book_value", "target_function", "shortage_quantity", "shortage_amount",
        "surplus_quantity", "surplus_amount", "nonconforming_quantity", "nonconforming_amount",
    )
    conn = connect()
    asset = conn.execute("SELECT * FROM assets WHERE id=?", (asset_id,)).fetchone()
    if not asset:
        conn.close()
        return jsonify(error="Предмет не найден"), 404
    updates = {}
    try:
        for field in allowed:
            if field in data:
                if field in INVENTORY_NUMERIC_FIELDS:
                    updates[field] = parse_nonnegative_number(data[field], INVENTORY_NUMERIC_FIELDS[field])
                elif field == "name":
                    updates[field] = (data[field] or "").strip()
                    if not updates[field]:
                        raise ValueError("Название обязательно")
                elif field == "current_room_id":
                    updates[field] = data[field] or None
                else:
                    updates[field] = data[field]
    except ValueError as exc:
        conn.close()
        return jsonify(error=str(exc)), 400

    next_status = updates.get("status", asset["status"])
    new_room_id = updates.get("current_room_id", asset["current_room_id"])
    if new_room_id and not conn.execute("SELECT id FROM rooms WHERE id=?", (new_room_id,)).fetchone():
        conn.close()
        return jsonify(error="Аудитория не найдена"), 404
    if not new_room_id and next_status != "Ожидает распределения":
        conn.close()
        return jsonify(error="Для предмета выберите аудиторию"), 400

    try:
        for field, value in updates.items():
            old_value = asset[field]
            if old_value == value:
                continue
            conn.execute(f"UPDATE assets SET {field}=? WHERE id=?", (value, asset_id))
            audit(conn, "Редактирование предмета", "Предмет", asset_id,
                  str(old_value), str(value), user["id"])
            if field == "current_room_id":
                conn.execute(
                    "INSERT INTO movement_history(id,asset_id,from_room_id,to_room_id,moved_at,moved_by_user_id)"
                    " VALUES(?,?,?,?,?,?)",
                    (str(uuid.uuid4()), asset_id, old_value, value, now(), user["id"]),
                )
                audit(conn, "Перемещение", "Предмет", asset_id,
                      str(old_value), str(value), user["id"])
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return jsonify(ok=True)


@app.post("/api/assets/<asset_id>/move")
def move_asset(asset_id):
    user = require_role("Администратор", "Инвентаризатор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    room_id = (request.get_json(silent=True) or {}).get("room_id")
    conn = connect()
    asset = conn.execute("SELECT * FROM assets WHERE id=?", (asset_id,)).fetchone()
    room = conn.execute("SELECT * FROM rooms WHERE id=?", (room_id,)).fetchone()
    if not asset or not room:
        conn.close()
        return jsonify(error="Предмет или аудитория не найдена"), 404
    old_room = asset["current_room_id"]
    if old_room == room_id:
        conn.close()
        return jsonify(ok=True, moved=False)
    conn.execute("UPDATE assets SET current_room_id=? WHERE id=?", (room_id, asset_id))
    conn.execute(
        "INSERT INTO movement_history(id,asset_id,from_room_id,to_room_id,moved_at,moved_by_user_id)"
        " VALUES(?,?,?,?,?,?)",
        (str(uuid.uuid4()), asset_id, old_room, room_id, now(), user["id"]),
    )
    audit(conn, "Перемещение", "Предмет", asset_id, str(old_room), str(room_id), user["id"])
    conn.commit()
    conn.close()
    return jsonify(ok=True)


@app.post("/api/scan")
def scan():
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    payload = (request.json or {}).get("payload", "")
    try:
        kind, object_id = decrypt_payload(payload)
    except Exception:
        return jsonify(error="QR-код не удалось расшифровать"), 400
    conn = connect()
    if kind == "room":
        room = conn.execute("SELECT * FROM rooms WHERE id=?", (object_id,)).fetchone()
        assets = conn.execute(
            "SELECT id,name,status FROM assets WHERE current_room_id=?", (object_id,)
        ).fetchall()
        conn.close()
        if not room:
            return jsonify(error="Аудитория не найдена"), 404
        return jsonify(kind="room", room=dict(room), assets=[dict(a) for a in assets])
    asset = conn.execute(
        "SELECT a.*,r.number room_number FROM assets a LEFT JOIN rooms r ON r.id=a.current_room_id "
        "WHERE a.id=?", (object_id,)
    ).fetchone()
    conn.close()
    if not asset:
        return jsonify(error="Предмет не найден"), 404
    return jsonify(kind="asset", asset=dict(asset))


@app.get("/api/history")
def history():
    if not current_user():
        return jsonify(error="Требуется авторизация"), 401
    object_id = request.args.get("object")
    operation = request.args.get("operation")
    date_from = request.args.get("date_from")
    date_to = request.args.get("date_to")
    user_id = request.args.get("user")
    clauses, params = [], []
    if object_id:
        search = f"%{object_id.strip()}%"
        clauses.append(
            "(h.object_id LIKE ? OR a.name LIKE ? OR a.inventory_number LIKE ? "
            "OR r.number LIKE ? OR r.name LIKE ? OR h.old_value LIKE ? OR h.new_value LIKE ? "
            "OR old_room.number LIKE ? OR old_room.name LIKE ? "
            "OR new_room.number LIKE ? OR new_room.name LIKE ?)"
        )
        params.extend([search] * 11)
    if operation:
        clauses.append("h.operation=?"); params.append(operation)
    if date_from:
        clauses.append("h.created_at>=?"); params.append(date_from)
    if date_to:
        clauses.append("h.created_at<?")
        params.append(date_to if "T" in date_to else f"{date_to}T24")
    if user_id:
        clauses.append("h.user_id=?"); params.append(user_id)
    sql = (
        "SELECT h.id,h.operation,h.object_type,h.object_id,"
        "COALESCE(old_room.number,h.old_value) old_value,"
        "COALESCE(new_room.number,h.new_value) new_value,"
        "old_room.name old_room_name,new_room.name new_room_name,"
        "h.created_at,h.user_id,u.full_name,COALESCE(a.name,r.name,h.object_id) object_name "
        "FROM audit_log h LEFT JOIN users u ON u.id=h.user_id "
        "LEFT JOIN assets a ON a.id=h.object_id LEFT JOIN rooms r ON r.id=h.object_id "
        "LEFT JOIN rooms old_room ON old_room.id=h.old_value "
        "LEFT JOIN rooms new_room ON new_room.id=h.new_value"
    )
    if clauses:
        sql += " WHERE " + " AND ".join(clauses)
    sql += " ORDER BY h.created_at DESC LIMIT 500"
    conn = connect()
    rows = conn.execute(sql, params).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.post("/api/users")
def create_user():
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    data = request.json or {}
    full_name, login_name = (data.get("full_name") or "").strip(), (data.get("login") or "").strip()
    temp_password, role = data.get("temporary_password") or "", data.get("role") or ""
    if not all([full_name, login_name, temp_password]) or role not in ("Администратор", "Инвентаризатор", "Наблюдатель"):
        return jsonify(error="Проверьте ФИО, логин, пароль и роль"), 400
    conn = connect()
    if conn.execute("SELECT id FROM users WHERE login=?", (login_name,)).fetchone():
        conn.close()
        return jsonify(error="Логин уже существует"), 400
    user_id = str(uuid.uuid4())
    conn.execute(
        "INSERT INTO users(id,full_name,login,password_hash,role,is_active,temporary_password,created_at)"
        " VALUES(?,?,?,?,?,?,?,?)",
        (user_id, full_name, login_name,
         bcrypt.hashpw(temp_password.encode(), bcrypt.gensalt()).decode(), role, 1, 1, now()),
    )
    audit(conn, "Создание пользователя", "Пользователь", user_id, None, full_name, user["id"])
    conn.commit()
    conn.close()
    return jsonify(id=user_id)


@app.get("/api/users")
def list_users():
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    conn = connect()
    rows = conn.execute(
        "SELECT id,full_name,login,role,is_active,temporary_password,created_at "
        "FROM users ORDER BY created_at DESC"
    ).fetchall()
    conn.close()
    return jsonify([dict(row) for row in rows])


@app.post("/api/users/<user_id>/deactivate")
def deactivate_user(user_id):
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    if user["id"] == user_id:
        return jsonify(error="Нельзя деактивировать текущего пользователя"), 400
    conn = connect()
    target = conn.execute("SELECT id FROM users WHERE id=?", (user_id,)).fetchone()
    if not target:
        conn.close()
        return jsonify(error="Пользователь не найден"), 404
    conn.execute("UPDATE users SET is_active=0 WHERE id=?", (user_id,))
    audit(conn, "Деактивация пользователя", "Пользователь", user_id, "Активен", "Деактивирован", user["id"])
    conn.commit()
    conn.close()
    return jsonify(ok=True)


@app.post("/api/import")
def import_excel():
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    uploaded = request.files.get("file")
    if not uploaded:
        return jsonify(error="Файл не передан"), 400
    path = UPLOAD_DIR / f"{uuid.uuid4().hex}.xlsx"
    uploaded.save(path)
    try:
        created = import_accounting_excel(path, user["id"])
    except ValueError as exc:
        return jsonify(error=str(exc)), 400
    finally:
        path.unlink(missing_ok=True)
    return jsonify(created=created)


@app.get("/api/export")
def export_excel():
    user = require_role("Администратор")
    if not user:
        return jsonify(error="Недостаточно прав"), 403
    path = export_full_registry()
    return send_file(path, as_attachment=True, download_name=os.path.basename(path),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", "5000")), debug=False)
