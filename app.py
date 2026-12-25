"""Демо кабинета оптовика: заказ из Excel, проверка строк, КП в PDF.

Запуск: py app.py [--port 8765] [--import файл.xlsx]
Сделки в Битрикс24 имитируются записью в таблицу deals.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import secrets
import sqlite3
import zipfile
from contextlib import closing
from datetime import datetime
from decimal import Decimal, InvalidOperation
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import openpyxl
import pymupdf

ROOT = Path(__file__).resolve().parent
SAMPLE = ROOT / "data" / "primer.xlsx"
FONTS = Path("C:/Windows/Fonts")
MAX_UPLOAD = 2 * 1024 * 1024
MAX_UNPACKED = 30 * 1024 * 1024
MAX_LINES = 1000

# Демо-приглашения: код -> (покупатель, колонка цены в выгрузке)
INVITES = {
    "demo-a": ("Покупатель А", "Цена А, ₽"),
    "demo-b": ("Покупатель Б", "Цена Б, ₽"),
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS buyers(
    id INTEGER PRIMARY KEY, name TEXT NOT NULL, invite TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS sessions(
    token TEXT PRIMARY KEY, buyer_id INTEGER NOT NULL REFERENCES buyers(id));
CREATE TABLE IF NOT EXISTS stock(art TEXT PRIMARY KEY, qty INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS prices(
    buyer_id INTEGER NOT NULL, art TEXT NOT NULL, kop INTEGER NOT NULL,
    PRIMARY KEY(buyer_id, art));
CREATE TABLE IF NOT EXISTS drafts(
    id TEXT PRIMARY KEY, buyer_id INTEGER NOT NULL, source TEXT NOT NULL,
    lines TEXT NOT NULL, created TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS orders(
    id INTEGER PRIMARY KEY AUTOINCREMENT, draft_id TEXT UNIQUE NOT NULL,
    buyer_id INTEGER NOT NULL, lines TEXT NOT NULL, total INTEGER NOT NULL,
    created TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS deals(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER UNIQUE NOT NULL REFERENCES orders(id));
"""

# Русские буквы, которые выглядят как латинские: в артикулах их часто путают.
LOOKALIKES = str.maketrans("АВЕКМНОРСТХУ", "ABEKMHOPCTXY")


class ApiError(Exception):
    def __init__(self, status: int, message: str):
        super().__init__(message)
        self.status = status


def norm_art(value: object) -> str:
    text = re.sub(r"[\s\u00ad]+", "", str(value or ""))
    return re.sub(r"[\u2010-\u2015\u2212]", "-", text).upper().translate(LOOKALIKES)


def parse_qty(value: object) -> int | None:
    """Целое положительное количество или None."""
    try:
        number = Decimal(str(value).strip().replace(",", "."))
    except InvalidOperation:
        return None
    if not number.is_finite() or number != number.to_integral_value():
        return None
    return int(number) if 0 < number <= 1_000_000 else None


def now() -> str:
    return datetime.now().strftime("%d.%m.%Y %H:%M")


# ---------- Excel ----------

def open_book(data: bytes) -> openpyxl.Workbook:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            if sum(item.file_size for item in archive.infolist()) > MAX_UNPACKED:
                raise ApiError(413, "Файл слишком большой.")
        return openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except ApiError:
        raise
    except Exception as error:
        raise ApiError(400, "Не получилось прочитать файл. Нужен Excel в формате .xlsx.") from error


def find_table(book: openpyxl.Workbook, *headers: str) -> list[dict[str, object]] | None:
    """Строки первого листа, где в первых 10 строках есть все нужные заголовки."""
    for sheet in book.worksheets:
        rows = sheet.iter_rows(values_only=True)
        for _, row in zip(range(10), rows):
            names = [str(cell or "").strip() for cell in row]
            if all(header in names for header in headers):
                index = {header: names.index(header) for header in headers}
                result: list[dict[str, object]] = []
                for data_row in rows:
                    item = {h: data_row[i] if i < len(data_row) else None for h, i in index.items()}
                    result.append(item)
                    if len(result) > MAX_LINES * 5:
                        break
                return result
    return None


def parse_order(data: bytes) -> list[dict]:
    table = find_table(open_book(data), "Артикул", "Количество, шт.")
    if table is None:
        raise ApiError(400, "В файле нет колонок «Артикул» и «Количество, шт.».")
    lines = []
    for pos, row in enumerate(table, 1):
        art, qty = row["Артикул"], row["Количество, шт."]
        if art is None and qty is None:
            continue
        lines.append({"pos": pos, "art": norm_art(art)[:40], "qty": "" if qty is None else str(qty)[:20]})
    if not lines:
        raise ApiError(400, "В файле нет ни одной позиции.")
    if len(lines) > MAX_LINES:
        raise ApiError(400, f"В файле больше {MAX_LINES} позиций.")
    return lines


def import_stock(db: sqlite3.Connection, data: bytes) -> int:
    """Полная замена остатков и цен данными из выгрузки."""
    columns = [column for _, column in INVITES.values()]
    table = find_table(open_book(data), "Артикул", "Остаток, шт.", *columns)
    if table is None:
        raise ApiError(400, "В выгрузке нет нужных колонок.")
    with db:
        db.execute("DELETE FROM stock")
        db.execute("DELETE FROM prices")
        for invite, (name, _) in INVITES.items():
            db.execute("INSERT OR IGNORE INTO buyers(name, invite) VALUES(?,?)", (name, invite))
        ids = {row["invite"]: row["id"] for row in db.execute("SELECT id, invite FROM buyers")}
        count = 0
        for row in table:
            if row["Артикул"] is None:
                continue
            art = norm_art(row["Артикул"])
            db.execute("INSERT INTO stock VALUES(?,?)", (art, int(row["Остаток, шт."] or 0)))
            for invite, (_, column) in INVITES.items():
                if row[column] is not None:
                    kop = int((Decimal(str(row[column])) * 100).to_integral_value())
                    db.execute("INSERT INTO prices VALUES(?,?,?)", (ids[invite], art, kop))
            count += 1
    return count


# ---------- Проверка заказа ----------

def evaluate(db: sqlite3.Connection, buyer_id: int, lines: list[dict]) -> dict:
    """Проверяет строки по текущим остаткам и ценам этого покупателя."""
    goods = {
        row["art"]: row
        for row in db.execute(
            "SELECT s.art, s.qty, p.kop FROM stock s JOIN prices p ON p.art = s.art AND p.buyer_id = ?",
            (buyer_id,),
        )
    }
    first: dict[str, dict] = {}
    sums: dict[str, int] = {}
    for line in lines:
        qty = parse_qty(line["qty"])
        if qty:
            sums[line["art"]] = sums.get(line["art"], 0) + qty

    result, total = [], 0
    for line in lines:
        art, qty, item = line["art"], parse_qty(line["qty"]), goods.get(line["art"])
        issue = None
        if item is None:
            text = f"Артикул {art} не найден. Исправьте его или удалите строку." if art else "Артикул не указан."
            issue = {"type": "unknown", "text": text}
        elif qty is None:
            issue = {"type": "qty", "text": "Количество должно быть целым числом больше нуля."}
        elif art in first:
            issue = {
                "type": "duplicate",
                "text": f"{art} уже есть в позиции {first[art]['pos']}. Объединить до {sums[art]} шт.?",
                "suggest": sums[art],
            }
        elif qty > item["qty"]:
            text = f"Запрошено {qty} шт., доступно {item['qty']}."
            if item["qty"] <= 0:
                text = "Товара сейчас нет на складе."
            issue = {"type": "shortage", "text": text, "suggest": max(item["qty"], 0)}
        if item is not None:
            first.setdefault(art, line)

        price = item["kop"] if item else None
        amount = price * qty if item and qty and issue is None else None
        total += amount or 0
        view = {
            "pos": line["pos"], "art": art, "qty": qty if qty is not None else line["qty"],
            "stock": item["qty"] if item else None, "price": price, "sum": amount, "issue": issue,
        }
        if line.get("was") is not None and price is not None and line["was"] != price:
            view["was"] = line["was"]
        result.append(view)
    return {"lines": result, "total": total, "issues": sum(1 for line in result if line["issue"])}


def get_draft(db: sqlite3.Connection, buyer_id: int, draft_id: str) -> sqlite3.Row:
    row = db.execute("SELECT * FROM drafts WHERE id = ? AND buyer_id = ?", (draft_id, buyer_id)).fetchone()
    if row is None:
        raise ApiError(404, "Заказ не найден.")
    return row


def draft_view(db: sqlite3.Connection, buyer_id: int, draft_id: str) -> dict:
    draft = get_draft(db, buyer_id, draft_id)
    return {"id": draft_id, "source": draft["source"], **evaluate(db, buyer_id, json.loads(draft["lines"]))}


def create_draft(db: sqlite3.Connection, buyer_id: int, source: str, lines: list[dict]) -> dict:
    draft_id = secrets.token_urlsafe(12)
    with db:
        db.execute("INSERT INTO drafts VALUES(?,?,?,?,?)", (draft_id, buyer_id, source, json.dumps(lines), now()))
    return draft_view(db, buyer_id, draft_id)


def edit_draft(db: sqlite3.Connection, buyer_id: int, draft_id: str, change: dict) -> dict:
    with db:
        db.execute("BEGIN IMMEDIATE")
        draft = get_draft(db, buyer_id, draft_id)
        if db.execute("SELECT 1 FROM orders WHERE draft_id = ?", (draft_id,)).fetchone():
            raise ApiError(409, "Заказ уже отправлен, изменить его нельзя.")
        lines = json.loads(draft["lines"])
        line = next((item for item in lines if item["pos"] == change.get("pos")), None)
        if line is None:
            raise ApiError(404, "Позиция не найдена.")
        action = change.get("action")
        if action == "delete":
            lines.remove(line)
        elif action == "merge":
            same = [item for item in lines if item["art"] == line["art"]]
            keep = same[0]
            keep["qty"] = str(sum(parse_qty(item["qty"]) or 0 for item in same))
            lines = [item for item in lines if item is keep or item["art"] != line["art"]]
        elif action == "set":
            if "qty" in change:
                line["qty"] = str(change["qty"])[:20]
            if "art" in change:
                line["art"] = norm_art(change["art"])[:40]
        else:
            raise ApiError(400, "Неизвестное действие.")
        db.execute("UPDATE drafts SET lines = ? WHERE id = ?", (json.dumps(lines), draft_id))
    return draft_view(db, buyer_id, draft_id)


def order_view(db: sqlite3.Connection, buyer_id: int, order_id: int) -> dict:
    row = db.execute(
        "SELECT o.*, d.id AS deal FROM orders o JOIN deals d ON d.order_id = o.id WHERE o.id = ? AND o.buyer_id = ?",
        (order_id, buyer_id),
    ).fetchone()
    if row is None:
        raise ApiError(404, "Заказ не найден.")
    return {
        "id": row["id"], "deal": row["deal"], "total": row["total"],
        "created": row["created"], "lines": json.loads(row["lines"]),
    }


def confirm(db: sqlite3.Connection, buyer_id: int, draft_id: str, seen_total: object) -> dict:
    """Создаёт заказ и одну сделку. Повторный вызов возвращает тот же заказ."""
    with db:
        db.execute("BEGIN IMMEDIATE")
        draft = get_draft(db, buyer_id, draft_id)
        done = db.execute("SELECT id FROM orders WHERE draft_id = ?", (draft_id,)).fetchone()
        if done:
            return order_view(db, buyer_id, done["id"])
        check = evaluate(db, buyer_id, json.loads(draft["lines"]))
        if check["issues"] or not check["lines"]:
            raise ApiError(422, "Сначала исправьте отмеченные строки.")
        if check["total"] != seen_total:
            raise ApiError(409, "Цены или остатки изменились. Проверьте заказ ещё раз.")
        lines = [{key: line[key] for key in ("pos", "art", "qty", "price", "sum")} for line in check["lines"]]
        order_id = db.execute(
            "INSERT INTO orders(draft_id, buyer_id, lines, total, created) VALUES(?,?,?,?,?)",
            (draft_id, buyer_id, json.dumps(lines), check["total"], now()),
        ).lastrowid
        db.execute("INSERT INTO deals(order_id) VALUES(?)", (order_id,))
        return order_view(db, buyer_id, order_id)


def repeat(db: sqlite3.Connection, buyer_id: int, order_id: int) -> dict:
    order = order_view(db, buyer_id, order_id)
    lines = [
        {"pos": pos, "art": line["art"], "qty": str(line["qty"]), "was": line["price"]}
        for pos, line in enumerate(order["lines"], 1)
    ]
    return create_draft(db, buyer_id, f"Повтор заказа № {order_id}", lines)


# ---------- PDF ----------

def rub(kop: int) -> str:
    text = f"{kop / 100:,.2f}".replace(",", "\u00a0").replace(".", ",")
    return text.removesuffix(",00") + "\u00a0₽"


def fix_hyphens(doc: pymupdf.Document) -> None:
    """Возвращает обычный дефис в таблицы символов, иначе артикул копируется из PDF с мягким переносом."""
    for xref in range(1, doc.xref_length()):
        kind, value = doc.xref_get_key(xref, "ToUnicode")
        if kind == "xref":
            cmap = int(value.split()[0])
            data = doc.xref_stream(cmap)
            doc.update_stream(cmap, re.sub(rb"(?i)<(?:00ad|2010)>(?=\s*(?:\n|\r|$))", b"<002d>", data))


def make_pdf(buyer: str, lines: list[dict], total: int) -> bytes:
    regular, bold = pymupdf.Font(fontfile=str(FONTS / "arial.ttf")), pymupdf.Font(fontfile=str(FONTS / "arialbd.ttf"))
    doc = pymupdf.open()
    ink, muted = (0.09, 0.13, 0.2), (0.42, 0.46, 0.53)
    columns = [(50, "№", False), (90, "Артикул", False), (320, "Кол-во, шт.", True), (430, "Цена", True), (545, "Сумма", True)]
    page, y = None, 0.0

    def put(x: float, text: str, size: float = 10, strong: bool = False, right: bool = False, color=ink) -> None:
        font = bold if strong else regular
        writer = pymupdf.TextWriter(page.rect, color=color)
        writer.append((x - font.text_length(text, size) if right else x, y), text, font=font, fontsize=size)
        writer.write_text(page)

    def header() -> None:
        for x, title, right in columns:
            put(x, title, 9, right=right, color=muted)
        page.draw_line((50, y + 7), (545, y + 7), color=ink, width=0.8)

    page, y = doc.new_page(width=595, height=842), 64.0
    put(50, "Коммерческое предложение", 20, strong=True)
    y += 22
    put(50, f"{buyer}, {now()}. Цены по договору покупателя.", 10, color=muted)
    y += 36
    header()
    for number, line in enumerate(lines, 1):
        y += 20
        if y > 780:
            page, y = doc.new_page(width=595, height=842), 60.0
            header()
            y += 20
        put(50, str(number), color=muted)
        put(90, line["art"])
        put(320, str(line["qty"]), right=True)
        put(430, rub(line["price"]), right=True)
        put(545, rub(line["sum"]), right=True)
    y += 12
    page.draw_line((50, y), (545, y), color=ink, width=0.8)
    y += 22
    put(50, "Итого", 13, strong=True)
    put(545, rub(total), 13, strong=True, right=True)
    doc.subset_fonts()
    fix_hyphens(doc)
    return doc.tobytes(garbage=4, deflate=True)


# ---------- HTTP ----------

class Handler(BaseHTTPRequestHandler):
    db_path: Path
    protocol_version = "HTTP/1.1"

    def log_message(self, *args) -> None:
        pass

    def connect(self) -> sqlite3.Connection:
        return connect(self.db_path)

    def reply(self, status: int, body: bytes, kind: str, extra: dict[str, str] | None = None) -> None:
        self.send_response(status)
        headers = {
            "Content-Type": kind, "Content-Length": str(len(body)), "Cache-Control": "no-store",
            "X-Content-Type-Options": "nosniff", **(extra or {}),
        }
        for key, value in headers.items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def json(self, data: object, status: int = 200, extra: dict[str, str] | None = None) -> None:
        self.reply(status, json.dumps(data, ensure_ascii=False).encode(), "application/json; charset=utf-8", extra)

    def body(self) -> bytes:
        size = int(self.headers.get("Content-Length") or 0)
        if size > MAX_UPLOAD:
            self.close_connection = True
            raise ApiError(413, "Файл больше 2 МБ.")
        return self.rfile.read(size)

    def token(self) -> str:
        cookie = SimpleCookie(self.headers.get("Cookie", "")).get("sid")
        return cookie.value if cookie else ""

    def buyer(self, db: sqlite3.Connection) -> sqlite3.Row:
        row = db.execute(
            "SELECT b.* FROM sessions s JOIN buyers b ON b.id = s.buyer_id WHERE s.token = ?", (self.token(),)
        ).fetchone()
        if row is None:
            raise ApiError(401, "Войдите по приглашению.")
        return row

    def handle_request(self) -> None:
        try:
            raw = self.body()
            with closing(self.connect()) as db:
                self.route(db, raw)
        except ApiError as error:
            self.json({"error": str(error)}, error.status)
        except Exception as error:  # noqa: BLE001
            print("Ошибка:", repr(error))
            self.json({"error": "Внутренняя ошибка."}, 500)

    do_GET = do_POST = handle_request

    def route(self, db: sqlite3.Connection, raw: bytes) -> None:
        path, method = self.path.split("?")[0], self.command

        def payload() -> dict:
            try:
                data = json.loads(raw or b"{}")
            except ValueError as error:
                raise ApiError(400, "Некорректный запрос.") from error
            if not isinstance(data, dict):
                raise ApiError(400, "Некорректный запрос.")
            return data

        if (method, path) == ("GET", "/"):
            return self.reply(200, (ROOT / "static" / "index.html").read_bytes(), "text/html; charset=utf-8")
        if (method, path) == ("POST", "/api/login"):
            row = db.execute("SELECT * FROM buyers WHERE invite = ?", (str(payload().get("invite")),)).fetchone()
            if row is None:
                raise ApiError(403, "Приглашение не найдено.")
            token = secrets.token_urlsafe(32)
            with db:
                db.execute("INSERT INTO sessions VALUES(?,?)", (token, row["id"]))
            cookie = f"sid={token}; HttpOnly; SameSite=Strict; Path=/"
            return self.json({"name": row["name"]}, extra={"Set-Cookie": cookie})

        buyer = self.buyer(db)
        uid = buyer["id"]
        if (method, path) == ("GET", "/api/me"):
            return self.json({"name": buyer["name"]})
        if (method, path) == ("POST", "/api/logout"):
            with db:
                db.execute("DELETE FROM sessions WHERE token = ?", (self.token(),))
            return self.json({})
        if (method, path) == ("GET", "/api/sample"):
            return self.reply(200, sample_order(), "application/octet-stream")
        if (method, path) == ("POST", "/api/upload"):
            return self.json(create_draft(db, uid, "Заказ из Excel", parse_order(raw)))
        if (method, path) == ("GET", "/api/orders"):
            ids = db.execute("SELECT id FROM orders WHERE buyer_id = ? ORDER BY id DESC", (uid,)).fetchall()
            return self.json([order_view(db, uid, row["id"]) for row in ids])

        if match := re.fullmatch(r"/api/drafts/([\w-]+)(?:/(edit|confirm|pdf))?", path):
            draft_id, action = match.groups()
            if method == "GET" and action is None:
                return self.json(draft_view(db, uid, draft_id))
            if method == "POST" and action == "edit":
                return self.json(edit_draft(db, uid, draft_id, payload()))
            if method == "POST" and action == "confirm":
                return self.json(confirm(db, uid, draft_id, payload().get("total")))
            if method == "GET" and action == "pdf":
                view = draft_view(db, uid, draft_id)
                if view["issues"] or not view["lines"]:
                    raise ApiError(422, "Сначала исправьте отмеченные строки.")
                return self.pdf(make_pdf(buyer["name"], view["lines"], view["total"]))
        if match := re.fullmatch(r"/api/orders/(\d{1,12})/(repeat|pdf)", path):
            order_id, action = int(match[1]), match[2]
            if method == "POST" and action == "repeat":
                return self.json(repeat(db, uid, order_id))
            if method == "GET" and action == "pdf":
                order = order_view(db, uid, order_id)
                return self.pdf(make_pdf(buyer["name"], order["lines"], order["total"]))
        raise ApiError(404, "Не найдено.")

    def pdf(self, data: bytes) -> None:
        self.reply(200, data, "application/pdf", {"Content-Disposition": 'attachment; filename="kp.pdf"'})


def sample_order() -> bytes:
    """Файл покупателя для демо: только лист заказа, без цен из выгрузки."""
    book = openpyxl.load_workbook(SAMPLE)
    for name in book.sheetnames[1:]:
        del book[name]
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def connect(path: Path) -> sqlite3.Connection:
    db = sqlite3.connect(path, timeout=10)
    db.row_factory = sqlite3.Row
    return db


def make_server(db_path: Path, port: int, stock_file: Path | None = None) -> ThreadingHTTPServer:
    with closing(connect(db_path)) as db:
        db.executescript(SCHEMA)
        empty = db.execute("SELECT COUNT(*) FROM stock").fetchone()[0] == 0
        if stock_file or empty:
            print("Загружено артикулов:", import_stock(db, (stock_file or SAMPLE).read_bytes()))
    handler = type("DemoHandler", (Handler,), {"db_path": db_path})
    return ThreadingHTTPServer(("127.0.0.1", port), handler)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Демо кабинета оптовика")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--import", dest="stock_file", type=Path, help="новая выгрузка остатков и цен")
    options = parser.parse_args()
    server = make_server(ROOT / "data" / "demo.db", options.port, options.stock_file)
    print(f"Кабинет открыт: http://127.0.0.1:{options.port}/", flush=True)
    server.serve_forever()
