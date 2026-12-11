import io
import sqlite3
import tempfile
import unittest
import uuid
from pathlib import Path

from openpyxl import Workbook, load_workbook

import database

_test_directory = tempfile.TemporaryDirectory()
database.DB_PATH = Path(_test_directory.name) / "inventory.sqlite3"

import app as inventory_app
import excel_service
from database import connect, now
from security import encrypt_payload


class InventoryTests(unittest.TestCase):
    def setUp(self):
        database.DB_PATH = Path(_test_directory.name) / f"{self._testMethodName}.sqlite3"
        database.DB_PATH.unlink(missing_ok=True)
        inventory_app.init_db("admin", "Admin123!")
        self.client = inventory_app.app.test_client()
        response = self.client.post(
            "/api/login",
            json={"login": "admin", "password": "Admin123!"},
        )
        self.assertEqual(response.status_code, 200)
        with connect() as conn:
            self.admin_id = conn.execute("SELECT id FROM users WHERE login='admin'").fetchone()["id"]

    def tearDown(self):
        with connect() as conn:
            object_ids = [
                row["id"] for row in conn.execute(
                    "SELECT id FROM assets UNION SELECT id FROM rooms"
                )
            ]
        qr_directory = Path(excel_service.__file__).with_name("qrcodes")
        for object_id in object_ids:
            for extension in ("png", "pdf"):
                (qr_directory / f"{object_id}.{extension}").unlink(missing_ok=True)

    def create_room(self, number):
        room_id = str(uuid.uuid4())
        payload = encrypt_payload("room", room_id)
        with connect() as conn:
            conn.execute(
                "INSERT INTO rooms(id,number,name,qr_payload,created_at) VALUES(?,?,?,?,?)",
                (room_id, number, f"Аудитория {number}", payload, now()),
            )
        return room_id

    def insert_asset(self, name, room_id, **overrides):
        asset_id = str(uuid.uuid4())
        values = {
            "id": asset_id,
            "name": name,
            "category": "техника",
            "inventory_number": f"INV-{asset_id[:6]}",
            "current_room_id": room_id,
            "status": "В наличии",
            "note": "Примечание",
            "unit": "шт.",
            "price": 250.0,
            "actual_quantity": 3.0,
            "actual_amount": 750.0,
            "account_number": "101.04",
            "accounting_quantity": 3.0,
            "book_value": 700.0,
            "target_function": "Учебная",
            "shortage_quantity": 1.0,
            "shortage_amount": 250.0,
            "surplus_quantity": 2.0,
            "surplus_amount": 500.0,
            "nonconforming_quantity": 1.0,
            "nonconforming_amount": 250.0,
            "qr_payload": encrypt_payload("asset", asset_id),
            "created_at": now(),
        }
        values.update(overrides)
        columns = ", ".join(values)
        placeholders = ", ".join("?" for _ in values)
        with connect() as conn:
            conn.execute(
                f"INSERT INTO assets({columns}) VALUES({placeholders})",
                tuple(values.values()),
            )
        return asset_id

    def test_inventory_entry_and_room_change_are_recorded(self):
        first_room = self.create_room("101")
        second_room = self.create_room("102")
        response = self.client.post(
            "/api/assets",
            json={
                "name": "Ноутбук",
                "category": "техника",
                "current_room_id": first_room,
                "price": 250,
                "actual_quantity": 3,
                "actual_amount": 750,
                "accounting_quantity": 2,
                "book_value": 500,
                "shortage_quantity": 1,
                "shortage_amount": 250,
            },
        )
        self.assertEqual(response.status_code, 200, response.json)
        asset_id = response.json["id"]

        with connect() as conn:
            asset = conn.execute("SELECT * FROM assets WHERE id=?", (asset_id,)).fetchone()
        self.assertEqual(asset["actual_quantity"], 3)
        self.assertEqual(asset["actual_amount"], 750)
        self.assertEqual(asset["accounting_quantity"], 2)
        self.assertEqual(asset["shortage_amount"], 250)

        response = self.client.patch(
            f"/api/assets/{asset_id}",
            json={"current_room_id": second_room},
        )
        self.assertEqual(response.status_code, 200, response.json)
        with connect() as conn:
            self.assertEqual(
                conn.execute(
                    "SELECT current_room_id FROM assets WHERE id=?", (asset_id,)
                ).fetchone()["current_room_id"],
                second_room,
            )
            movement = conn.execute(
                "SELECT from_room_id,to_room_id FROM movement_history WHERE asset_id=?",
                (asset_id,),
            ).fetchone()
        self.assertEqual(movement["from_room_id"], first_room)
        self.assertEqual(movement["to_room_id"], second_room)
        history = self.client.get("/api/history?object=Аудитория%20101").get_json()
        move_record = next(row for row in history if row["operation"] == "Перемещение")
        self.assertEqual(move_record["old_value"], "101")
        self.assertEqual(move_record["new_value"], "102")
        with connect() as conn:
            payload = conn.execute("SELECT qr_payload FROM assets WHERE id=?", (asset_id,)).fetchone()["qr_payload"]
        scan_response = self.client.post("/api/scan", json={"payload": payload})
        self.assertEqual(scan_response.json["asset"]["room_number"], "102")

        response = self.client.post(
            f"/api/assets/{asset_id}/move",
            json={"room_id": first_room},
        )
        self.assertEqual(response.status_code, 200, response.json)
        response = self.client.post(
            f"/api/assets/{asset_id}/move",
            json={"room_id": first_room},
        )
        self.assertFalse(response.json["moved"])
        with connect() as conn:
            movement_count = conn.execute(
                "SELECT COUNT(*) amount FROM movement_history WHERE asset_id=?",
                (asset_id,),
            ).fetchone()["amount"]
        self.assertEqual(movement_count, 2)

        response = self.client.post(
            "/api/assets",
            json={"name": "Некорректный предмет", "current_room_id": first_room, "price": -1},
        )
        self.assertEqual(response.status_code, 400)

    def test_asset_search_and_suggestions_ignore_cyrillic_case(self):
        self.insert_asset("Монитор Dell", None, inventory_number="INV-MON-01")

        search_response = self.client.get("/api/assets?search=мОнИтОр")
        suggestion_response = self.client.get("/api/assets/suggestions?q=МОНИ")

        self.assertEqual(search_response.status_code, 200)
        self.assertEqual([asset["name"] for asset in search_response.json], ["Монитор Dell"])
        self.assertEqual(suggestion_response.status_code, 200)
        self.assertIn("Монитор Dell", suggestion_response.json)

    def test_export_contains_full_inventory_and_import_creates_waiting_assets_with_qr(self):
        room_id = self.create_room("201")
        self.insert_asset("Ноутбук", room_id)
        self.insert_asset(
            "Стойка",
            None,
            inventory_number="INV-UNASSIGNED",
            actual_quantity=2.0,
            actual_amount=80.0,
            price=40.0,
            accounting_quantity=2.0,
            book_value=80.0,
            shortage_quantity=0.0,
            shortage_amount=0.0,
            surplus_quantity=0.0,
            surplus_amount=0.0,
            nonconforming_quantity=0.0,
            nonconforming_amount=0.0,
        )

        export_path = Path(excel_service.export_full_registry())
        try:
            workbook = load_workbook(export_path, data_only=True)
            self.assertEqual(len(workbook.sheetnames), 6)
            sheet = workbook["Инвентаризационная опись"]
            self.assertEqual(
                [cell.value for cell in sheet[1]],
                excel_service.INVENTORY_HEADERS,
            )
            self.assertEqual(sheet["B2"].value, "Ноутбук")
            self.assertEqual(sheet["F2"].value, 3)
            self.assertEqual(sheet["G2"].value, 750)
            self.assertEqual(sheet["B3"].value, "Итого по аудитории: 201")
            self.assertEqual(sheet["G3"].value, 750)
            self.assertEqual(sheet["B4"].value, "Стойка")
            self.assertEqual(sheet["G4"].value, 80)
            self.assertEqual(sheet["B5"].value, "Итого по аудитории: Не распределено")
            workbook.close()

            created = excel_service.import_accounting_excel(str(export_path), self.admin_id)
            self.assertEqual(created, 2)
            with connect() as conn:
                imported = conn.execute(
                    "SELECT * FROM assets WHERE status='Ожидает распределения' ORDER BY name"
                ).fetchall()
            self.assertEqual([asset["name"] for asset in imported], ["Ноутбук", "Стойка"])
            imported_notebook = imported[0]
            self.assertEqual(imported_notebook["actual_quantity"], 3)
            self.assertEqual(imported_notebook["shortage_amount"], 250)
            self.assertTrue(imported_notebook["qr_payload"])
            qr_path = Path(excel_service.__file__).with_name("qrcodes") / f"{imported_notebook['id']}.png"
            self.assertTrue(qr_path.exists())
        finally:
            export_path.unlink(missing_ok=True)

    def test_import_official_inventory_form_with_split_headers_and_repeated_pages(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Лист_1"
        sheet.cell(row=2, column=4, value="Наименование объекта нефинансового актива")
        columns = [0, 3, 10, 18, 21, 26, 33, 35, 38, 44, 47, 50, 55, 56, 58, 60, 61, 65, 68]

        def add_numbered_header(row_number):
            for ordinal, column in enumerate(columns, start=1):
                sheet.cell(row=row_number, column=column + 1, value=ordinal)

        def add_asset(row_number, values):
            for ordinal, value in values.items():
                sheet.cell(row=row_number, column=columns[ordinal - 1] + 1, value=value)

        add_numbered_header(5)
        add_asset(6, {
            1: 1, 2: "МФУ", 3: "INV-FORM-1", 4: "шт.", 5: 1250.5,
            6: "—", 7: "—", 8: "—", 9: "—", 10: "2.21.34",
            11: 2, 12: 2501, 13: "—", 14: "—", 15: 1, 16: 1250.5,
            17: "—", 18: "—", 19: "Проверить при распределении",
        })
        sheet.cell(row=7, column=4, value="Итого по странице")
        sheet.cell(row=8, column=4, value="Наименование объекта нефинансового актива")
        add_numbered_header(10)
        add_asset(11, {
            1: 2, 2: "Монитор", 3: "INV-FORM-2", 4: "шт.", 5: 850,
            6: 2, 7: 1700, 8: "Обесценен", 9: "Учебная", 10: "2.21.36",
            11: 2, 12: 1700, 13: 1, 14: 850, 15: 0, 16: 0,
            17: 1, 18: 850, 19: "Есть повреждение",
        })
        sheet.cell(row=12, column=4, value="Материальные ценности проверены комиссией")
        upload = io.BytesIO()
        workbook.save(upload)
        workbook.close()
        upload.seek(0)

        response = self.client.post(
            "/api/import",
            data={"file": (upload, "inventory.xlsx")},
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 200, response.json)
        self.assertEqual(response.json["created"], 2)
        with connect() as conn:
            imported = conn.execute(
                "SELECT * FROM assets ORDER BY source_sequence"
            ).fetchall()
        first, second = imported
        self.assertEqual(first["source_sequence"], 1)
        self.assertEqual(first["inventory_number"], "INV-FORM-1")
        self.assertEqual(first["actual_quantity"], 0)
        self.assertEqual(first["actual_amount"], 0)
        self.assertEqual(first["accounting_quantity"], 2)
        self.assertEqual(first["book_value"], 2501)
        self.assertEqual(first["surplus_quantity"], 1)
        self.assertEqual(first["source_status"], "—")
        self.assertEqual(first["note"], "Проверить при распределении")
        self.assertEqual(second["source_sequence"], 2)
        self.assertEqual(second["source_status"], "Обесценен")
        self.assertEqual(second["shortage_amount"], 850)
        self.assertEqual(second["nonconforming_amount"], 850)
        self.assertEqual(second["target_function"], "Учебная")
        self.assertEqual(second["status"], "Ожидает распределения")

    def test_room_edit_keeps_unique_number_and_refreshes_qr_label(self):
        room_id = self.create_room("301")
        self.create_room("302")

        response = self.client.patch(
            f"/api/rooms/{room_id}",
            json={"number": "303", "name": "Новая аудитория"},
        )
        self.assertEqual(response.status_code, 200, response.json)
        with connect() as conn:
            room = conn.execute("SELECT number,name FROM rooms WHERE id=?", (room_id,)).fetchone()
        self.assertEqual((room["number"], room["name"]), ("303", "Новая аудитория"))
        qr_path = Path(excel_service.__file__).with_name("qrcodes") / f"{room_id}.png"
        self.assertTrue(qr_path.exists())

        duplicate_response = self.client.patch(
            f"/api/rooms/{room_id}",
            json={"number": "302"},
        )
        self.assertEqual(duplicate_response.status_code, 400)
        with connect() as conn:
            number = conn.execute("SELECT number FROM rooms WHERE id=?", (room_id,)).fetchone()["number"]
        self.assertEqual(number, "303")

    def test_existing_database_is_migrated_without_losing_assets(self):
        legacy_path = Path(_test_directory.name) / "legacy.sqlite3"
        legacy_path.unlink(missing_ok=True)
        database.DB_PATH = legacy_path
        asset_id = str(uuid.uuid4())
        with sqlite3.connect(legacy_path) as conn:
            conn.execute(
                "CREATE TABLE assets("
                "id TEXT PRIMARY KEY,name TEXT NOT NULL,category TEXT NOT NULL,inventory_number TEXT,"
                "current_room_id TEXT,status TEXT NOT NULL,note TEXT,unit TEXT,price REAL,account_number TEXT,"
                "book_value REAL,target_function TEXT,qr_payload TEXT,created_at TEXT NOT NULL)"
            )
            conn.execute(
                "INSERT INTO assets(id,name,category,status,price,created_at) VALUES(?,?,?,?,?,?)",
                (asset_id, "Старый предмет", "оборудование", "В наличии", 125.0, now()),
            )

        inventory_app.init_db("admin", "Admin123!")
        with connect() as conn:
            asset = conn.execute("SELECT * FROM assets WHERE id=?", (asset_id,)).fetchone()
        self.assertEqual(asset["name"], "Старый предмет")
        self.assertIsNone(asset["source_sequence"])
        self.assertIsNone(asset["source_status"])
        self.assertEqual(asset["actual_quantity"], 1)
        self.assertEqual(asset["actual_amount"], 125)
        self.assertEqual(asset["accounting_quantity"], 1)
        self.assertEqual(asset["shortage_amount"], 0)


if __name__ == "__main__":
    unittest.main()
