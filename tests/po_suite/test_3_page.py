"""Part 3: a person makes a PO on the page, and we look at what (simulated) Odoo gets."""
import re

import pytest

from tests import fake_odoo

from .helpers import decision
from .page import Page


def sent(order, sim):
    return [(l["product_id"], l["product_qty"], l["price_unit"]) for l in sim.lines_of(order["id"])]


# ---------------- rules for each type of PO ----------------
def test_looking_around_writes_nothing_to_odoo(open_page, sim):
    page = open_page().glass().generate()
    page.at.radio[0].set_value("Other products PO")
    page.run()
    assert sim.writes() == []


def test_the_app_never_confirms_an_order(open_page, sim):
    open_page().glass().order()
    assert {meth for m, meth in sim.calls if m == "purchase.order"} == {"search_read", "create", "read", "message_post"}


def test_nothing_is_created_before_the_document_is_generated(open_page, sim):
    page = open_page().glass().create()
    assert "Generate the .docx first" in page.warnings() and sim.orders == {}


def test_the_order_header(open_page, sim):
    page = open_page().glass().type("Project / PO Number", "INO-777")
    o = page.order()
    assert (o["partner_id"], o["project_id"], o["origin"], o["user_id"]) == (300, 12, "INO-777 / Glass PO", 2)
    assert (o["incoterm_id"], o["payment_term_id"]) == (4, 3)                    # DAP and 30 Days are the defaults
    assert re.fullmatch(r"\d{4}-\d\d-\d\d 12:00:00", o["date_planned"])
    (att,) = sim.attached
    assert (att["res_model"], att["res_id"]) == ("purchase.order", o["id"]) and "INO-777" in att["name"]
    assert "Test Vendor" in page.attached_text() and "$650.00" in page.attached_text()    # (40 + 25) ft² x $10
    (po, body, is_html), = sim.chat
    assert po == o["id"] and "INO-777" in body and is_html is True
    assert o["name"] in page.shown()


def test_an_unknown_requisitioner_is_no_problem(open_page, sim):
    assert "user_id" not in open_page().glass().type("Requisitioner", "Somebody Else").order()


# ---------------- aluminium ----------------
def test_aluminium_quantity_and_price_can_be_changed(open_page, sim):
    page = open_page().aluminium().al_pick(0, "03111-MF").al_set("price", 0, 40.0).al_set("qty", 0, 7)
    page.al_set("price", 1, 55.0).al_set("qty", 2, 0)                            # the third line is not needed
    assert sent(page.order(), sim) == [(911, 7.0, 40.0), (912, 1.0, 55.0)]


def test_a_finish_that_nobody_picked_goes_on_the_generic_product_with_a_warning(open_page, sim):
    page = open_page().aluminium()
    assert page.al("prod")[0].value is None and "No Odoo product selected" in page.warnings()
    order = page.order()
    assert [p for p, _, _ in sent(order, sim)] == [910, 912, 910]
    assert "generic product" in page.warnings()


# ---------------- other products (decisions of Stephan, Dec 8 2026) ----------------
def test_glass_aluminium_and_a_service_on_one_order(open_page, sim):
    page = open_page().other(project="INO-035 Test Job").set("Number of lines", 3)
    page.other_line(0, "INOV-900", 12.5, 20).other_line(1, "03111-MF", 4, 41.25).other_line(2, "Freight", 1, 150)
    o = page.order()
    assert sent(o, sim) == [(901, 12.5, 20.0), (911, 4.0, 41.25), (920, 1.0, 150.0)]
    # the project tag stays only on the service (rule 3)
    assert [bool(l["analytic_distribution"]) for l in sim.order_lines[o["id"]]] == [False, False, True]


def test_vendor_products_first_then_all_and_only_products_of_odoo(open_page, sim):
    options = open_page().other().box("Product 1").options
    stars = [o.startswith("★") for o in options]
    assert stars == [True] + [False] * (len(options) - 1) and "Gasket" in options[0]
    assert len(options) == len(fake_odoo.PRODUCTS)


def test_a_vendor_with_no_prices_can_still_get_an_order(open_page, sim):
    sim.vendors.append(sim.vendor(301, "New Vendor"))
    page = open_page().other("New Vendor").other_line(0, "Dual Lock", 6, 9.5)
    assert "no price for this product" in page.shown()
    assert sent(page.order(), sim) == [(931, 6.0, 9.5)]


@pytest.mark.parametrize("qty, price", [(99, 0.5), (100, 0.5), (999, 0.5), (1000, 0.4)])
def test_the_price_follows_the_quantity(open_page, sim, qty, price):
    page = open_page().other().other_line(0, "Gasket", qty)
    assert page.number("Unit price 1").value == pytest.approx(price)
    assert ("Below the vendor minimum" in page.shown()) is (qty < 100)


def test_a_typed_price_stays_when_the_quantity_changes(open_page, sim):
    page = open_page().other().other_line(0, "Dual Lock", 1, 8.5).set("Qty 1", 5.0)
    assert page.number("Unit price 1").value == 8.5


def test_another_product_does_not_keep_the_price_of_the_first(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 100, 150).other_line(0, "Gasket")
    assert page.number("Unit price 1").value == pytest.approx(0.5)


def test_an_empty_line_blocks_and_fewer_lines_unblock(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150)
    page.set("Number of lines", 2)
    assert page.button("Create Draft PO").disabled and "line 2" in page.warnings()
    page.set("Number of lines", 1)
    assert not page.button("Create Draft PO").disabled
    assert len(sent(page.order(), sim)) == 1


def test_quantity_zero_is_left_out_and_only_zeros_cannot_be_ordered(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 0, 150)
    assert page.button("Create Draft PO").disabled
    page.set("Number of lines", 2).other_line(1, "Dual Lock", 2.5, 3.33)
    assert sent(page.order(), sim) == [(931, 2.5, 3.33)]


def test_the_same_product_on_2_lines_stays_2_lines(open_page, sim):
    page = open_page().other().set("Number of lines", 2)
    page.other_line(0, "Dual Lock", 1, 3).other_line(1, "Dual Lock", 2, 4)
    assert sent(page.order(), sim) == [(931, 1.0, 3.0), (931, 2.0, 4.0)]


def test_the_maximum_of_50_lines(open_page, sim):
    page = open_page().other().set("Number of lines", 50)
    for i in range(50):
        box = page.box(f"Product {i + 1}")
        box.select(next(o for o in box.options if "Gasket" in o))
    page.run()
    assert len(sent(page.order(), sim)) == 50


def test_without_a_project_it_is_a_stock_order(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150)
    assert "stock order" in page.shown()
    assert "project_id" not in page.order() and "NOT linked" in page.shown()


# ---------------- Odoo has a problem ----------------
def test_odoo_refuses_the_order_then_the_second_try_works(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150).generate()
    sim.fail("purchase.order", "create")
    page.create()
    assert "simulated Odoo error" in page.warnings() and sim.orders == {}
    page.create()
    assert len(sim.orders) == 1 and not page.at.error


def test_no_answer_from_odoo_gives_a_message(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150).generate()
    sim.fail("purchase.order", "create", "timeout")
    assert "did not answer" in page.create().warnings()


def test_the_product_list_does_not_load(open_page, sim):
    sim.fail("product.product", "search_read", times=99)
    page = open_page().other()
    assert "Could not load Odoo products" in page.warnings()
    assert not any("Create Draft PO" in str(b.label) for b in page.at.button)


def test_the_vendor_prices_do_not_load_then_prices_are_typed(open_page, sim):
    sim.fail("product.supplierinfo", "search_read", times=99)
    page = open_page().other()
    assert "Type the prices by hand" in page.warnings()
    assert sent(page.other_line(0, "Gasket", 100, 0.55).order(), sim) == [(930, 100.0, 0.55)]


def test_payment_terms_do_not_load_then_the_order_goes_without_them(open_page, sim):
    sim.fail("account.payment.term", "search_read", times=99)
    order = open_page().other().other_line(0, "Freight", 1, 150).order()
    assert "payment_term_id" not in order and order["incoterm_id"] == 4


def test_the_project_list_does_not_load_then_the_page_stops(open_page, sim):
    sim.fail("project.project", "search_read", times=99)
    page = open_page()
    assert "Could not load projects" in page.warnings() and len(page.at.button) == 0


@decision
def test_today_a_po_can_be_made_with_the_number_ino_only(open_page, sim):
    assert open_page().glass().order()["origin"] == "INO- / Glass PO"           # DECISION 6: stop or allow?


def test_a_second_visitor_starts_with_an_empty_page(open_page, sim):
    open_page().other().other_line(0, "Freight", 1, 150).generate()
    other = Page(sim).other().other_line(0, "Freight", 1, 150).create()
    assert "Generate the .docx first" in other.warnings() and sim.orders == {}
