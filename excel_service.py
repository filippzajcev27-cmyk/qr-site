from datetime import datetime
import math
from pathlib import Path
import re
import sqlite3
import uuid
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.exceptions import InvalidFileException

from database import connect
from qr_service import make_qr
from security import encrypt_payload


EXPORT_DIR = Path(__file__).with_name("exports")
EXPORT_DIR.mkdir(exist_ok=True)

INVENTORY_HEADERS = [
    "N п/п",
    "Наименование объекта нефинансового актива",
    "Номер (код) объекта учёта (инвентарный или иной)",
    "Единица измерения",
    "Цена (оценочная стоимость), руб",
    "Количество",
    "Сумма, руб.",
    "Статус объекта учёта",
    "Целевая функция актива",
    "Номер (код) счёта",
    "Количество (по бухгалтерскому учёту)",
    "Балансовая стоимость, руб",
    "Недостача: количество",
    "Недостача: сумма, руб.",
    "Излишки: количество",
    "Излишки: сумма, руб.",
    "Не соответствует условиям актива: количество",
    "Не соответствует условиям актива: сумма, руб.",
    "Примечание",
]

INVENTORY_FIELDS = {
    "source_sequence": 0,
    "name": 1,
    "inventory_number": 2,
    "unit": 3,
    "price": 4,
    "actual_quantity": 5,
    "actual_amount": 6,
    "source_status": 7,
    "target_function": 8,
    "account_number": 9,
    "accounting_quantity": 10,
    "book_value": 11,
    "shortage_quantity": 12,
    "shortage_amount": 13,
    "surplus_quantity": 14,
    "surplus_amount": 15,
    "nonconforming_quantity": 16,
    "nonconforming_amount": 17,
    "note": 18,
}


def _normalize_header(value):
    text = str(value or "").strip().lower().replace("ё", "е")
    return re.sub(r"[^0-9a-zа-я]+", "", text)


def _field_for_header(value):
    header = _normalize_header(value)
    if header in {"nпп", "пп", "номерпп"} or "порядковыйномер" in header:
        return "source_sequence"
    if "наименован" in header or header in {"название", "предмет"}:
        return "name"
    if "недостача" in header:
        return "shortage_amount" if "сумм" in header else "shortage_quantity"
    if "излиш" in header:
        return "surplus_amount" if "сумм" in header else "surplus_quantity"
    if "несоответ" in header or "неудовлетвор" in header:
        return "nonconforming_amount" if "сумм" in header else "nonconforming_quantity"
    if "количеств" in header and ("бух" in header or "учет" in header or "учетн" in header):
        return "accounting_quantity"
    if "балансов" in header:
        return "book_value"
    if "целев" in header:
        return "target_function"
    if "статус" in header:
        return "source_status"
    if "инвентар" in header or ("номер" in header and "объект" in header):
        return "inventory_number"
    if "счет" in header or "счёт" in str(value or "").lower():
        return "account_number"
    if "единиц" in header or header in {"едизм", "едизмера"}:
        return "unit"
    if "цен" in header or "оценочн" in header:
        return "price"
    if "сумм" in header and ("факт" in header or "балансов" not in header):
        return "actual_amount"
    if "количеств" in header and ("факт" in header or header in {"количество", "количеств"}):
        return "actual_quantity"
    if "примеч" in header or "коммент" in header:
        return "note"
    if "категор" in header:
        return "category"
    if "аудитор" in header or "помещен" in header:
        return "room"
    return None


def _number(value, label, default=0):
    if value is None or value == "" or str(value).strip() in {"-", "—", "–"}:
        return default
    if isinstance(value, bool):
        raise ValueError(f"В поле «{label}» должно быть число не меньше нуля")
    try:
        text = str(value).strip().replace("\u00a0", "").replace(" ", "")
        if "," in text and "." in text:
            if text.rfind(",") > text.rfind("."):
                text = text.replace(".", "").replace(",", ".")
            else:
                text = text.replace(",", "")
        else:
            text = text.replace(",", ".")
        result = float(text)
    except (TypeError, ValueError):
        raise ValueError(f"В поле «{label}» должно быть число не меньше нуля")
    if not math.isfinite(result) or result < 0:
        raise ValueError(f"В поле «{label}» должно быть число не меньше нуля")
    return result


def _text(value):
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    result = str(value).strip()
    return result or None


def _is_number(value, expected):
    if isinstance(value, bool) or value is None:
        return False
    try:
        return float(str(value).strip().replace(",", ".")) == expected
    except (TypeError, ValueError):
        return False


def _find_inventory_form_table(workbook):
    ordinal_fields = {
        1: "source_sequence",
        2: "name",
        3: "inventory_number",
        4: "unit",
        5: "price",
        6: "actual_quantity",
        7: "actual_amount",
        8: "source_status",
        9: "target_function",
        10: "account_number",
        11: "accounting_quantity",
        12: "book_value",
        13: "shortage_quantity",
        14: "shortage_amount",
        15: "surplus_quantity",
        16: "surplus_amount",
        17: "nonconforming_quantity",
        18: "nonconforming_amount",
        19: "note",
    }
    for worksheet in workbook.worksheets:
        recent_rows = []
        for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            ordinal_columns = {
                ordinal: index
                for index, value in enumerate(row)
                for ordinal in ordinal_fields
                if _is_number(value, ordinal)
            }
            if len(ordinal_columns) == len(ordinal_fields):
                name_column = ordinal_columns[2]
                has_name_header = any(
                    name_column < len(previous)
                    and _field_for_header(previous[name_column]) == "name"
                    for previous in recent_rows
                )
                if has_name_header:
                    fields = {
                        field: ordinal_columns[ordinal]
                        for ordinal, field in ordinal_fields.items()
                    }
                    return worksheet, row_number + 1, fields, ordinal_columns
            recent_rows.append(row)
            if len(recent_rows) > 8:
                recent_rows.pop(0)
    return None


def _find_import_table(workbook):
    inventory_form = _find_inventory_form_table(workbook)
    if inventory_form:
        return inventory_form

    candidates = []
    for worksheet in workbook.worksheets:
        for header_row, values in enumerate(
            worksheet.iter_rows(min_row=1, max_row=50, values_only=True), start=1
        ):
            if len(values) >= 19 and _field_for_header(values[1]) == "name":
                positional = dict(INVENTORY_FIELDS)
                score = len(positional)
            else:
                positional = {}
                for index, value in enumerate(values):
                    field = _field_for_header(value)
                    if field and field not in positional:
                        positional[field] = index
                score = len(positional)
            if "name" in positional and score >= 3:
                candidates.append(
                    (
                        score,
                        worksheet,
                        header_row,
                        positional,
                        len(values) >= 19 and _field_for_header(values[1]) == "name",
                    )
                )
    if not candidates:
        raise ValueError("Не найдена строка заголовков с названием предмета и учетными данными")
    _, worksheet, header_row, fields, positional = max(candidates, key=lambda candidate: candidate[0])

    data_start = header_row + 1
    if positional:
        for row_index, row in enumerate(
            worksheet.iter_rows(
                min_row=header_row + 1,
                max_row=header_row + 8,
                max_col=19,
                values_only=True,
            ),
            start=header_row + 1,
        ):
            if len(row) == 19 and all(value == expected for value, expected in zip(row, range(1, 20))):
                data_start = row_index + 1
                break
    return worksheet, data_start, fields, None

def export_full_registry():
    conn = connect()
    rooms = {room["id"]: room["number"] for room in conn.execute("SELECT id, number FROM rooms")}
    assets = conn.execute(
        "SELECT a.*, r.number room_number FROM assets a LEFT JOIN rooms r ON r.id=a.current_room_id"
    ).fetchall()
    movements = conn.execute(
        """SELECT m.*, a.name asset_name, rf.number from_room, rt.number to_room, u.full_name
           FROM movement_history m
           JOIN assets a ON a.id=m.asset_id
           LEFT JOIN rooms rf ON rf.id=m.from_room_id
           LEFT JOIN rooms rt ON rt.id=m.to_room_id
           JOIN users u ON u.id=m.moved_by_user_id"""
    ).fetchall()
    conn.close()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Сводка по аудиториям"
    sheet.append(["Аудитория", "Всего предметов", "В наличии", "Списано", "В ремонте"])
    for room_id, room_number in rooms.items():
        room_assets = [asset for asset in assets if asset["current_room_id"] == room_id]
        sheet.append([room_number, len(room_assets),
                      sum(asset["status"] == "В наличии" for asset in room_assets),
                      sum(asset["status"] == "Списано" for asset in room_assets),
                      sum(asset["status"] == "В ремонте" for asset in room_assets)])

    sheet = workbook.create_sheet("Имущество по аудиториям")
    sheet.append(["Аудитория", "Название", "Инвентарный номер", "Статус", "Категория"])
    for asset in sorted(assets, key=lambda item: (item["room_number"] or "", item["name"])):
        sheet.append([asset["room_number"] or "Не распределено", asset["name"],
                      asset["inventory_number"], asset["status"], asset["category"]])

    sheet = workbook.create_sheet("Полный реестр")
    sheet.append(["UUID", "Название", "Категория", "Инвентарный номер", "Аудитория", "Статус",
                  "Примечание", "Ед. изм.", "Цена", "Номер счёта", "Балансовая стоимость",
                  "Целевая функция", "№ п/п исходной описи", "Статус в исходной описи"])
    for asset in assets:
        sheet.append([asset["id"], asset["name"], asset["category"], asset["inventory_number"],
                      asset["room_number"], asset["status"], asset["note"], asset["unit"],
                      asset["price"], asset["account_number"], asset["book_value"],
                      asset["target_function"], asset["source_sequence"], asset["source_status"]])

    sheet = workbook.create_sheet("История перемещений")
    sheet.append(["Дата и время", "Предмет", "Откуда", "Куда", "ФИО пользователя"])
    for movement in movements:
        sheet.append([movement["moved_at"], movement["asset_name"], movement["from_room"] or "",
                      movement["to_room"] or "", movement["full_name"]])

    sheet = workbook.create_sheet("Списанное имущество")
    sheet.append(["Название", "Инвентарный номер", "Аудитория", "Цена", "Номер счёта"])
    for asset in assets:
        if asset["status"] == "Списано":
            sheet.append([asset["name"], asset["inventory_number"], asset["room_number"],
                          asset["price"], asset["account_number"]])

    sheet = workbook.create_sheet("Инвентаризационная опись")
    sheet.append(INVENTORY_HEADERS)
    assets_by_room = {}
    for asset in assets:
        assets_by_room.setdefault(asset["current_room_id"], []).append(asset)
    ordered_room_ids = sorted(rooms, key=lambda room_id: str(rooms[room_id]))
    if None in assets_by_room:
        ordered_room_ids.append(None)
    row_number = 1
    total_fields = {
        5: "actual_quantity",
        6: "actual_amount",
        10: "accounting_quantity",
        11: "book_value",
        12: "shortage_quantity",
        13: "shortage_amount",
        14: "surplus_quantity",
        15: "surplus_amount",
        16: "nonconforming_quantity",
        17: "nonconforming_amount",
    }
    for room_id in ordered_room_ids:
        room_assets = sorted(assets_by_room.get(room_id, []), key=lambda item: item["name"].lower())
        room_label = rooms.get(room_id, "Не распределено")
        totals = {column: 0 for column in total_fields}
        for asset in room_assets:
            price = _number(asset["price"], "Цена")
            actual_quantity = _number(asset["actual_quantity"], "Фактическое количество", 1)
            accounting_quantity = _number(asset["accounting_quantity"], "Бухгалтерское количество", 1)
            actual_amount = _number(asset["actual_amount"], "Фактическая сумма", price * actual_quantity)
            values = {
                "price": price,
                "actual_quantity": actual_quantity,
                "actual_amount": actual_amount,
                "accounting_quantity": accounting_quantity,
                "book_value": _number(asset["book_value"], "Балансовая стоимость"),
                "shortage_quantity": _number(asset["shortage_quantity"], "Недостача"),
                "shortage_amount": _number(asset["shortage_amount"], "Сумма недостачи"),
                "surplus_quantity": _number(asset["surplus_quantity"], "Излишки"),
                "surplus_amount": _number(asset["surplus_amount"], "Сумма излишков"),
                "nonconforming_quantity": _number(asset["nonconforming_quantity"], "Несоответствие"),
                "nonconforming_amount": _number(asset["nonconforming_amount"], "Сумма несоответствия"),
            }
            sheet.append([
                asset["source_sequence"] or row_number, asset["name"],
                asset["inventory_number"] or "", asset["unit"] or "шт.",
                values["price"], values["actual_quantity"], values["actual_amount"], asset["status"],
                asset["target_function"] or "", asset["account_number"] or "",
                values["accounting_quantity"], values["book_value"],
                values["shortage_quantity"], values["shortage_amount"],
                values["surplus_quantity"], values["surplus_amount"],
                values["nonconforming_quantity"], values["nonconforming_amount"], asset["note"] or "",
            ])
            for column, field in total_fields.items():
                totals[column] += values[field]
            row_number += 1
        if room_assets or room_id is not None:
            total_row = [""] * len(INVENTORY_HEADERS)
            total_row[1] = f"Итого по аудитории: {room_label}"
            for column, total in totals.items():
                total_row[column] = total
            sheet.append(total_row)

    widths = {
        "Сводка по аудиториям": [20, 20, 16, 16, 16],
        "Имущество по аудиториям": [20, 38, 24, 24, 25],
        "Полный реестр": [38, 35, 22, 24, 20, 22, 32, 14, 16, 18, 22, 24, 22, 28],
        "История перемещений": [24, 36, 20, 20, 28],
        "Списанное имущество": [36, 24, 20, 16, 18],
        "Инвентаризационная опись": [9, 40, 35, 18, 18, 14, 18, 24, 27, 21, 22, 22, 19, 19, 18, 18, 32, 20, 38],
    }
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        worksheet.sheet_view.showGridLines = False
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        worksheet.row_dimensions[1].height = 42
        for index, width in enumerate(widths[worksheet.title], start=1):
            worksheet.column_dimensions[worksheet.cell(row=1, column=index).column_letter].width = width
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        worksheet.sheet_properties.pageSetUpPr.fitToPage = True
        worksheet.page_setup.fitToWidth = 1
        worksheet.page_setup.fitToHeight = 0
        if worksheet.title == "Инвентаризационная опись":
            worksheet.page_setup.orientation = "landscape"
            worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A3
            worksheet.print_title_rows = "1:1"
            for row in worksheet.iter_rows(min_row=2, min_col=5, max_col=18):
                for cell in row:
                    if cell.column in {5, 7, 12, 14, 16, 18}:
                        cell.number_format = '#,##0.00;[Red]-#,##0.00;–'
                    elif cell.column in {6, 11, 13, 15, 17}:
                        cell.number_format = '#,##0.###'

    filename = f"inventory_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    path = EXPORT_DIR / filename
    workbook.save(path)
    workbook.close()
    return str(path)


def import_accounting_excel(path, user_id):
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except (InvalidFileException, zipfile.BadZipFile, OSError) as exc:
        raise ValueError("Не удалось прочитать Excel-файл") from exc

    conn = connect()
    created_assets = []
    row_number = 0
    try:
        worksheet, data_start, fields, ordinal_columns = _find_import_table(workbook)
        for row_number, row in enumerate(
            worksheet.iter_rows(min_row=data_start, values_only=True), start=data_start
        ):
            if ordinal_columns and all(
                column < len(row) and _is_number(row[column], ordinal)
                for ordinal, column in ordinal_columns.items()
            ):
                continue
            if ordinal_columns:
                sequence_column = fields["source_sequence"]
                sequence_value = row[sequence_column] if sequence_column < len(row) else None
                if sequence_value is None or str(sequence_value).strip() in {"", "-", "—", "–"}:
                    continue
            values = {field: row[index] if index < len(row) else None for field, index in fields.items()}
            name = _text(values.get("name"))
            if not name or name.lower().startswith("итого") or _field_for_header(name) == "name":
                continue
            source_sequence = None
            raw_sequence = values.get("source_sequence")
            if raw_sequence is not None and str(raw_sequence).strip() not in {"", "-", "—", "–"}:
                sequence_number = _number(raw_sequence, "N п/п")
                if not sequence_number.is_integer():
                    raise ValueError("В поле «N п/п» должен быть целый номер")
                source_sequence = int(sequence_number)
            price = _number(values.get("price"), "Цена")
            actual_quantity = _number(
                values.get("actual_quantity"),
                "Фактическое количество",
                0 if ordinal_columns else 1,
            )
            actual_amount = _number(values.get("actual_amount"), "Фактическая сумма", price * actual_quantity)
            accounting_quantity = _number(values.get("accounting_quantity"), "Бухгалтерское количество", 1)
            book_value = _number(values.get("book_value"), "Балансовая стоимость", price * accounting_quantity)
            numeric_fields = {
                "price": price,
                "actual_quantity": actual_quantity,
                "actual_amount": actual_amount,
                "accounting_quantity": accounting_quantity,
                "book_value": book_value,
                "shortage_quantity": _number(values.get("shortage_quantity"), "Недостача"),
                "shortage_amount": _number(values.get("shortage_amount"), "Сумма недостачи"),
                "surplus_quantity": _number(values.get("surplus_quantity"), "Излишки"),
                "surplus_amount": _number(values.get("surplus_amount"), "Сумма излишков"),
                "nonconforming_quantity": _number(values.get("nonconforming_quantity"), "Несоответствие"),
                "nonconforming_amount": _number(values.get("nonconforming_amount"), "Сумма несоответствия"),
            }
            asset_id = str(uuid.uuid4())
            created_at = datetime.utcnow().isoformat(timespec="seconds")
            qr_payload = encrypt_payload("asset", asset_id)
            category = _text(values.get("category")) or "прочее"
            asset = {
                "id": asset_id,
                "name": name,
                "category": category,
                "source_sequence": source_sequence,
                "source_status": _text(values.get("source_status")),
                "inventory_number": _text(values.get("inventory_number")),
                "status": "Ожидает распределения",
                "note": _text(values.get("note")),
                "unit": _text(values.get("unit")) or "шт.",
                "account_number": _text(values.get("account_number")),
                "target_function": _text(values.get("target_function")),
                "qr_payload": qr_payload,
                "created_at": created_at,
                **numeric_fields,
            }
            conn.execute(
                "INSERT INTO assets(id,name,category,source_sequence,source_status,inventory_number,"
                "current_room_id,status,note,unit,price,"
                "actual_quantity,actual_amount,account_number,accounting_quantity,book_value,target_function,"
                "shortage_quantity,shortage_amount,surplus_quantity,surplus_amount,nonconforming_quantity,"
                "nonconforming_amount,qr_payload,created_at) "
                "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (
                    asset_id, name, category, asset["source_sequence"], asset["source_status"],
                    asset["inventory_number"], None, asset["status"], asset["note"], asset["unit"],
                    price, actual_quantity, actual_amount, asset["account_number"],
                    accounting_quantity, book_value, asset["target_function"],
                    numeric_fields["shortage_quantity"], numeric_fields["shortage_amount"],
                    numeric_fields["surplus_quantity"], numeric_fields["surplus_amount"],
                    numeric_fields["nonconforming_quantity"], numeric_fields["nonconforming_amount"],
                    qr_payload, created_at,
                ),
            )
            conn.execute(
                "INSERT INTO audit_log(id,operation,object_type,object_id,old_value,new_value,user_id,created_at) "
                "VALUES(?,?,?,?,?,?,?,?)",
                (str(uuid.uuid4()), "Импорт из Excel", "Предмет", asset_id, None, name, user_id, created_at),
            )
            created_assets.append(asset)
        conn.commit()
    except (sqlite3.Error, ValueError, TypeError) as exc:
        conn.rollback()
        if isinstance(exc, ValueError) and row_number:
            raise ValueError(f"Ошибка в строке {row_number}: {exc}") from exc
        raise
    finally:
        conn.close()
        workbook.close()

    for asset in created_assets:
        make_qr(asset["qr_payload"], asset["name"], "Предмет", asset["id"])
    return len(created_assets)
