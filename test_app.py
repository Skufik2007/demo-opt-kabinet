"""Проверки кабинета на файле data/primer.xlsx. Запуск: py -m unittest -v"""

import io
import json
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from pathlib import Path

import openpyxl
import pymupdf

import app


def book(headers, rows):
    workbook = openpyxl.Workbook()
    workbook.active.append(headers)
    for row in rows:
        workbook.active.append(row)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


class Client:
    def __init__(self, base, invite=None):
        self.base, self.cookie = base, ""
        if invite:
            self.call("login", {"invite": invite})

    def raw(self, path, body=None):
        data = body if body is None or isinstance(body, bytes) else json.dumps(body).encode()
        request = urllib.request.Request(f"{self.base}/api/{path}", data=data, headers={"Cookie": self.cookie})
        try:
            with urllib.request.urlopen(request, timeout=20) as response:
                if response.headers["Set-Cookie"]:
                    self.cookie = response.headers["Set-Cookie"].split(";")[0]
                return response.status, response.read()
        except urllib.error.HTTPError as error:
            with error:
                return error.code, error.read()

    def call(self, path, body=None, expect=200):
        status, data = self.raw(path, body)
        assert status == expect, (status, data.decode())
        return json.loads(data)


class CabinetTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self.tmp.name) / "test.db"
        self.server = app.make_server(self.db_path, 0)
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        self.base = f"http://127.0.0.1:{self.server.server_port}"
        self.a, self.b = Client(self.base, "demo-a"), Client(self.base, "demo-b")
        self.sample = app.sample_order()

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.tmp.cleanup()

    def edit(self, draft, **change):
        return self.a.call(f"drafts/{draft['id']}/edit", change)

    def fixed(self):
        draft = self.a.call("upload", self.sample)
        self.edit(draft, action="merge", pos=28)
        self.edit(draft, action="delete", pos=29)
        return self.edit(draft, action="set", pos=30, qty=4)

    def deals(self):
        with closing(app.connect(self.db_path)) as db:
            return db.execute("SELECT COUNT(*) FROM deals").fetchone()[0]

    def test_all_row_errors_found(self):
        draft = self.a.call("upload", self.sample)
        issues = {line["pos"]: line["issue"] for line in draft["lines"] if line["issue"]}
        self.assertEqual(len(draft["lines"]), 30)
        self.assertEqual({pos: issue["type"] for pos, issue in issues.items()},
                         {28: "duplicate", 29: "unknown", 30: "shortage"})
        self.assertEqual(issues[28]["suggest"], 6)
        self.assertEqual(issues[30]["suggest"], 4)
        self.a.call(f"drafts/{draft['id']}/confirm", {"total": draft["total"]}, expect=422)
        self.assertEqual(self.a.raw(f"drafts/{draft['id']}/pdf")[0], 422)
        self.assertEqual(self.deals(), 0)

    def test_total_matches_independent_sum(self):
        source = openpyxl.load_workbook(app.SAMPLE)
        price = {row[0]: row[2] for row in source.worksheets[1].iter_rows(min_row=3, values_only=True)}
        quantity = {row[0]: row[1] for row in source.worksheets[0].iter_rows(min_row=3, max_row=29, values_only=True)}
        quantity.update({"K-003": 6, "K-028": 4})
        draft = self.fixed()
        self.assertEqual((draft["issues"], len(draft["lines"])), (0, 28))
        self.assertEqual(draft["total"], sum(price[art] * qty for art, qty in quantity.items()) * 100)

    def test_parallel_confirm_creates_one_deal(self):
        draft = self.fixed()
        with ThreadPoolExecutor(10) as pool:
            jobs = [pool.submit(self.a.call, f"drafts/{draft['id']}/confirm", {"total": draft["total"]}) for _ in range(20)]
            ids = {job.result()["id"] for job in jobs}
        self.assertEqual((len(ids), self.deals()), (1, 1))
        self.a.call(f"drafts/{draft['id']}/edit", {"action": "set", "pos": 1, "qty": 9}, expect=409)

    def test_buyers_are_isolated(self):
        draft = self.fixed()
        order = self.a.call(f"drafts/{draft['id']}/confirm", {"total": draft["total"]})
        self.assertEqual(draft["lines"][0]["price"], 52500)
        self.assertEqual(self.b.call("upload", self.sample)["lines"][0]["price"], 57500)
        self.assertEqual(self.b.call("orders"), [])
        for path, body in [(f"drafts/{draft['id']}", None), (f"drafts/{draft['id']}/pdf", None),
                           (f"drafts/{draft['id']}/confirm", {"total": draft["total"]}),
                           (f"drafts/{draft['id']}/edit", {"action": "delete", "pos": 1}),
                           (f"orders/{order['id']}/pdf", None), (f"orders/{order['id']}/repeat", {})]:
            self.b.call(path, body, expect=404)
        self.assertEqual(Client(self.base).raw("orders")[0], 401)
        self.assertEqual(len(openpyxl.load_workbook(io.BytesIO(self.a.raw("sample")[1])).sheetnames), 1)

    def test_repeat_uses_current_prices_and_stock(self):
        draft = self.fixed()
        order = self.a.call(f"drafts/{draft['id']}/confirm", {"total": draft["total"]})
        stale = self.fixed()
        headers = ["Артикул", "Остаток, шт.", "Цена А, ₽", "Цена Б, ₽"]
        with closing(app.connect(self.db_path)) as db:
            app.import_stock(db, book(headers, [["K-001", 1, 530.5, 575], ["K-002", 20, 550, 600]]))
        lines = self.a.call(f"orders/{order['id']}/repeat", {})["lines"]
        self.assertEqual((lines[0]["price"], lines[0]["was"], lines[0]["issue"]["type"]), (53050, 52500, "shortage"))
        self.assertIsNone(lines[1]["issue"])
        self.assertEqual(lines[2]["issue"]["type"], "unknown")
        self.a.call(f"drafts/{stale['id']}/confirm", {"total": stale["total"]}, expect=422)

    def test_price_change_before_confirm_is_shown(self):
        draft = self.a.call("upload", book(["Артикул", "Количество, шт."], [["K-001", 1]]))
        with closing(app.connect(self.db_path)) as db, db:
            db.execute("UPDATE prices SET kop = kop + 100 WHERE art = 'K-001'")
        self.a.call(f"drafts/{draft['id']}/confirm", {"total": draft["total"]}, expect=409)
        self.assertEqual(self.deals(), 0)

    def test_bad_files_and_quantities(self):
        headers = ["Артикул", "Количество, шт."]
        rows = [["к\u2011001 ", 2], ["K-002", 1.5], ["K-004", "abc"], ["K-005", -1], ["K-006", None], [None, 3], ["K-007", 25], ["K-007", 1]]
        types = [line["issue"] and line["issue"]["type"] for line in self.a.call("upload", book(headers, rows))["lines"]]
        self.assertEqual(types, [None, "qty", "qty", "qty", "qty", "unknown", "shortage", "duplicate"])
        for data in (b"not excel", b"", book(["A", "B"], [[1, 2]]), book(headers, [])):
            self.a.call("upload", data, expect=400)

    def test_pdf(self):
        draft = self.fixed()
        status, data = self.a.raw(f"drafts/{draft['id']}/pdf")
        text = "".join(page.get_text() for page in pymupdf.open(stream=data)).replace("\u00a0", " ")
        self.assertEqual(status, 200)
        self.assertIn("Коммерческое предложение", text)
        self.assertIn("K-028", text)
        self.assertIn(app.rub(draft["total"]).replace("\u00a0", " "), text)


if __name__ == "__main__":
    unittest.main()
