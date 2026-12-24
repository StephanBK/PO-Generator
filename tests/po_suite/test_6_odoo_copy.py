"""Part 6: the same steps against the REAL Odoo test copy. Off by default. See PLAN.md.

Makes its own vendor, product, project and files (names start with "00 PO-SUITE"), makes 2 draft POs and
writes DELETE-LIST-<time>.md. It deletes nothing.
"""
import base64
import os
from pathlib import Path

import pytest

import odoo_json2

from .copy_guard import PREFIX, Recorder, settings, switched_on
from .page import Page
from .sim import glass_file

pytestmark = [pytest.mark.odoo_copy,
              pytest.mark.skipif(not switched_on(), reason="the Odoo test copy is off (PO_SUITE_ODOO_COPY=yes turns it on)")]


@pytest.fixture(scope="module")
def recorder():
    url, db, key = settings()
    assert key, "PO_SUITE_ODOO_API_KEY is missing"
    rec = Recorder(url, db, Path(os.environ.get("PO_SUITE_REPORT_DIR") or "po-suite-reports"))   # refuses the live Odoo
    yield rec
    print(f"\nWHAT TO DELETE IN THE TEST COPY: {rec.report.resolve()}")


@pytest.fixture
def call(recorder, monkeypatch):
    import streamlit as st
    url, db, key = settings()
    for name, value in (("ODOO_URL", url), ("ODOO_DB", db), ("ODOO_API_KEY", key)):
        monkeypatch.setenv(name, value)
    real = odoo_json2.requests.post

    def post(url, json=None, **kw):                     # noqa: A002 - same name as requests
        r = real(url, json=json, **kw)
        if url.endswith("/create") and r.status_code < 400:
            vals = ((json or {}).get("vals_list") or [{}])[0]
            recorder.add(url.split("/json/2/")[1].split("/")[0], r.json(), str(vals.get("name") or vals.get("origin") or ""))
        return r
    monkeypatch.setattr(odoo_json2.requests, "post", post)
    st.cache_data.clear()
    yield lambda model, method, args, kwargs=None: odoo_json2.call(url, db, key, model, method, args, kwargs)
    st.cache_data.clear()


@pytest.fixture
def scene(call, recorder):
    tag = f"{PREFIX} {recorder.stamp} {len(recorder.rows)}"

    def make(model, **vals):
        return call(model, "create", [vals])[0]
    s = {"tag": tag, "vendor": make("res.partner", name=f"{tag} Vendor", is_company=True, supplier_rank=1),
         "project": make("project.project", name=f"{tag} Job"),
         "tape": make("product.product", name=f"{tag} tape", type="consu", is_storable=True, purchase_ok=True, standard_price=1.0)}
    tmpl = call("product.product", "read", [[s["tape"]]], {"fields": ["product_tmpl_id"]})[0]["product_tmpl_id"][0]
    make("product.supplierinfo", partner_id=s["vendor"], product_tmpl_id=tmpl, min_qty=0, price=2.0)
    task = make("project.task", name="SWR Cutlist", project_id=s["project"])
    make("ir.attachment", name="PO-SUITE_SWR_Glass_test.xlsx", type="binary", res_model="project.task", res_id=task,
         datas=base64.b64encode(glass_file([("W1", "GL-1", "24", "48", 8.0, 5, 40.0)])).decode())
    return s


def _made(call, recorder):
    po = [r["id"] for r in recorder.rows if r["model"] == "purchase.order"][-1]
    head = call("purchase.order", "read", [[po]], {"fields": ["state", "partner_id", "project_id", "amount_untaxed"]})[0]
    lines = call("purchase.order.line", "search_read", [[("order_id", "=", po)]],
                 {"fields": ["product_id", "product_qty", "price_unit", "analytic_distribution"]})
    return head, lines


def test_other_products_order_in_the_copy(call, scene, recorder):
    page = Page(None).other(f"{scene['tag']} Vendor", project=f"{scene['tag']} Job").other_line(0, f"{scene['tag']} tape", 12)
    page.type("Project / PO Number", scene["tag"]).generate().create()
    assert not page.at.error, [e.value for e in page.at.error]
    head, (line,) = _made(call, recorder)
    assert head["state"] == "draft" and head["partner_id"][0] == scene["vendor"] and head["project_id"][0] == scene["project"]
    assert (line["product_id"][0], line["product_qty"], line["price_unit"]) == (scene["tape"], 12, 2.0)
    assert head["amount_untaxed"] == pytest.approx(24.0) and not line["analytic_distribution"]      # rule 3


def test_glass_order_in_the_copy(call, scene, recorder):
    page = Page(None).glass(price=10.0, project=f"{scene['tag']} Job", vendor=f"{scene['tag']} Vendor")
    page.type("Project / PO Number", scene["tag"]).generate().create()
    assert not page.at.error, [e.value for e in page.at.error]
    head, (_line,) = _made(call, recorder)
    assert head["state"] == "draft" and head["amount_untaxed"] == pytest.approx(400.0)              # 40 ft² x $10


def test_the_second_click_makes_no_second_order_in_the_copy(call, scene, recorder):
    page = Page(None).glass(price=10.333, project=f"{scene['tag']} Job", vendor=f"{scene['tag']} Vendor")
    page.type("Project / PO Number", scene["tag"]).generate().create()
    assert not page.at.error, [e.value for e in page.at.error]
    before = [r["id"] for r in recorder.rows if r["model"] == "purchase.order"]
    page.create()
    assert [r["id"] for r in recorder.rows if r["model"] == "purchase.order"] == before
    assert "Nothing was created" in page.warnings()                              # Odoo gave the first order back
