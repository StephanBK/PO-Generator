"""The simulated Odoo of tests/fake_odoo.py, made stronger for the PO suite:
order numbers that count up, orders that stay, any vendors / products / files, and failures on demand.

It stands in for `requests.post`, so no request can leave the computer.
Failures: sim.fail(model, method) = Odoo answers 500. sim.fail(model, method, "timeout") = no answer.
sim.fail(model, method, "timeout_after") = no answer, but Odoo DID the work (the dangerous one).
"""
import base64
import io
import json

import pandas as pd
import requests
from docx import Document

from tests import fake_odoo
from tests.fake_odoo import FakeOdoo, _Response

WRITES = {"create", "write", "unlink", "message_post", "button_confirm", "button_cancel"}
GLASS_HEAD = ["Tag", "Glass Type", "Glass Width (1/16)", "Glass Height (1/16)", "Area Each (ft²)", "Qty", "Area Total (ft²)"]


def glass_file(rows, blank_rows=12, head=GLASS_HEAD, sheet="Glass") -> bytes:
    return _xlsx([[None] * len(head)] * blank_rows + [head] + [list(r) for r in rows], sheet)


def optimizer_file(rows, title="DETAILED CUT LIST", head=("Part Number", "Stock Length (ft)", "Cuts")) -> bytes:
    return _xlsx([["SUMMARY"], [None], [title], list(head)] + [list(r) for r in rows], "Sheet1")


def _xlsx(rows, sheet) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame(rows).to_excel(w, sheet_name=sheet, header=False, index=False)
    return buf.getvalue()


def docx_text(content: bytes) -> str:
    """All text of a Word file, tables too. Merged cells are read one time."""
    doc, out = Document(io.BytesIO(content)), []
    out += [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            seen = set()
            for c in row.cells:
                if c._tc not in seen:
                    seen.add(c._tc)
                    out.append(c.text)
    return "\n".join(out)


class PoSim(FakeOdoo):
    def __init__(self, hide_product_ids=()):
        super().__init__(hide_product_ids)
        self.products = list(fake_odoo.PRODUCTS)
        self.prices = [dict(r, date_start=False, date_end=False) for r in fake_odoo.SUPPLIERINFO]
        self.projects = [{"id": 12, "name": "INO-035 Test Job"}]
        self.vendors = [self.vendor(300, "Test Vendor")]
        self.users = [{"id": 2, "name": "Stephan Ketterer", "login": "sketterer@inovues.com"}]
        self.files = {"INO-035_SWR_Glass_test.xlsx": fake_odoo.glass_xlsx(), "cutting_list_test.xlsx": fake_odoo.optimizer_xlsx()}
        self.orders, self.order_lines, self.attached, self.chat = {}, {}, [], []
        self.failures = []

    @staticmethod
    def vendor(i, name):
        return {"id": i, "name": name, "email": "v@example.com", "phone": "", "street": "1 Main St", "street2": False,
                "city": "Houston", "state_id": [1, "Texas"], "zip": "77001", "country_id": [233, "United States"], "child_ids": []}

    def fail(self, model, method, how="error", times=1):
        self.failures.append([model, method, how, times])

    def writes(self):
        return [(m, meth) for m, meth in self.calls if meth in WRITES]

    def lines_of(self, po_id):
        return [l["vals"] for l in self.order_lines[po_id]]

    # ---------------- the HTTP door ----------------
    def post(self, url, json=None, headers=None, timeout=None):       # noqa: A002 - same name as requests
        model, method = url.split("/json/2/")[1].split("/")
        for f in self.failures:
            if f[:2] == [model, method] and f[3] > 0:
                f[3] -= 1
                if f[2] == "timeout_after":
                    super().post(url, json=json, headers=headers, timeout=timeout)
                    raise requests.ReadTimeout("simulated: no answer, but the work was done")
                if f[2] == "timeout":
                    raise requests.ReadTimeout("simulated: no answer")
                return _Response(500, {"message": "simulated Odoo error"})
        _no_nan(json)
        return super().post(url, json=json, headers=headers, timeout=timeout)

    # ---------------- records ----------------
    def _project_project__search_read(self, args, kw):
        return self.projects

    def _res_partner__search_read(self, args, kw):
        return [dict(v) for v in self.vendors]

    def _res_users__search_read(self, args, kw):
        return self.users

    def _ir_attachment__search_read(self, args, kw):
        return [{"id": i, "name": n, "res_id": 5, "create_date": "2026-11-01", "datas": base64.b64encode(c).decode()}
                for i, (n, c) in enumerate(self.files.items(), 1)]

    def _product_product__search_read(self, args, kw):
        saved, fake_odoo.PRODUCTS = fake_odoo.PRODUCTS, self.products
        try:
            return super()._product_product__search_read(args, kw)
        finally:
            fake_odoo.PRODUCTS = saved

    def _product_product__read(self, args, kw):
        return [{"id": p[0], "is_storable": p[4]} for p in self.products if p[0] in args[0]]

    def _product_supplierinfo__search_read(self, args, kw):
        partner = next(c[2] for c in args[0] if c[0] == "partner_id")
        return [r for r in self.prices if r["partner_id"][0] == partner]

    # ---------------- purchase orders ----------------
    def _purchase_order__create(self, args, kw):
        vals = args[0]
        self.created_orders.append(vals)
        assert vals["partner_id"] in [v["id"] for v in self.vendors], "the vendor does not exist"
        known = {p[0] for p in self.products}
        po = 76 + len(self.created_orders)
        tag = {"11": 100} if vals.get("project_id") else False
        rows = []
        for i, (_, _, l) in enumerate(vals["order_line"]):
            assert l["product_id"] in known, f"product {l['product_id']} does not exist"
            rows.append({"id": po * 100 + i, "product_id": [l["product_id"], "x"], "analytic_distribution": tag, "vals": l})
        self.orders[po], self.order_lines[po] = dict(vals, id=po, name=f"P{po:05d}", state="draft"), rows
        return po

    def _purchase_order__search_read(self, args, kw):
        want = {(field, op): value for field, op, value in args[0]}
        assert set(want) == {("origin", "="), ("partner_id", "="), ("state", "!=")}, args[0]
        return [{"id": o["id"], "name": o["name"], "state": o["state"],
                 "amount_untaxed": round(sum(round(l["product_qty"] * l["price_unit"], 2) for l in self.lines_of(o["id"])), 2)}
                for o in self.orders.values() if o["origin"] == want["origin", "="]
                and o["partner_id"] == want["partner_id", "="] and o["state"] != want["state", "!="]]

    def _purchase_order__read(self, args, kw):
        return [{"id": i, "name": self.orders[i]["name"]} for i in args[0]]

    def _purchase_order__message_post(self, args, kw):
        self.chat.append((args[0][0], kw["body"], kw.get("body_is_html")))
        return 1

    def _ir_attachment__create(self, args, kw):
        self.attached.append(args[0])
        return 500 + len(self.attached)

    def _purchase_order_line__search_read(self, args, kw):
        po = args[0][0][2]
        return [{k: v for k, v in l.items() if k != "vals"} for l in self.order_lines[po]]

    def _purchase_order_line__write(self, args, kw):
        ids, vals = args
        self.line_writes.append((list(ids), vals))
        for rows in self.order_lines.values():
            for l in rows:
                if l["id"] in ids:
                    l.update(vals)
        return True


def _no_nan(body):
    try:
        json.dumps(body, allow_nan=False)          # the real `requests` refuses NaN in the same way
    except ValueError as e:
        raise requests.exceptions.InvalidJSONError(str(e)) from e
