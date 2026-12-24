"""Part 4: suspected bugs of the page. Each test says what SHOULD happen."""
import pytest

from .helpers import must, suspected_bug
from .page import Page


# was BUG P1: the Word file on the order is the OLD one when something changes after 'Generate'
def test_the_attached_document_has_the_price_of_the_order(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150).generate()
    page.set("Unit price 1", 200.0).create()
    if sim.orders:                                      # stopping with "generate again" is also correct
        (l,) = sim.lines_of(77)
        assert l["price_unit"] == 200.0
        must("$200.00" in page.attached_text(), "Odoo says $200.00, the attached document says $150.00")


# was BUG P1: the Word file on the order can name another vendor
def test_the_attached_document_has_the_vendor_of_the_order(open_page, sim):
    sim.vendors.append(sim.vendor(301, "Second Vendor"))
    page = open_page().glass().generate().pick("Select Vendor", "Second Vendor").create()
    if sim.orders:
        assert sim.orders[77]["partner_id"] == 301
        must("Second Vendor" in page.attached_text(), "the order is for Second Vendor, the document is for Test Vendor")


# was BUG P4: a second click on 'Create Draft PO in Odoo' makes the same order again
def test_a_second_click_does_not_make_a_second_order(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150)
    page.order()
    page.create()
    must(len(sim.orders) == 1, f"{len(sim.orders)} orders in Odoo")


# was BUG P5: when a step after the order fails, the page shows only an error: the person orders again
@pytest.mark.parametrize("model, method", [("ir.attachment", "create"), ("purchase.order", "message_post"),
                                           ("purchase.order.line", "search_read")])
def test_a_half_finished_order_is_named_on_the_page(open_page, sim, model, method):
    page = open_page().other(project="INO-035 Test Job").other_line(0, "Freight", 1, 150).generate()
    sim.fail(model, method)
    page.create()
    assert len(sim.orders) == 1                         # Odoo has the order
    must("P00077" in page.shown(), f"the page does not name the order: {page.warnings()}")


@suspected_bug("BUG P6", "packaging, shipping, tax and other costs of a glass PO are in the document but not on the Odoo order")
def test_the_odoo_order_has_the_same_total_as_the_document(open_page, sim):
    page = open_page().glass().set("Shipping", 500.0)
    order = page.order()
    assert "$1,150.00" in page.attached_text()          # 650 + 500
    total = sum(l["product_qty"] * l["price_unit"] for l in sim.lines_of(order["id"]))
    must(round(total, 2) == 1150.00, f"document $1,150.00, Odoo ${total:,.2f}")


@suspected_bug("BUG P7", "an aluminium line set to quantity 0 still needs a product, so the order is blocked")
def test_a_line_with_quantity_zero_needs_no_product(sim_today):
    page = Page(sim_today).aluminium().al_pick(0, "03111-MF").al_set("price", 0, 40.0).al_set("qty", 2, 0)
    assert page.al("prod")[2].value is None             # 99999 is not in Odoo, and the line is not wanted
    page.generate().create()
    must(len(sim_today.orders) == 1, page.warnings())


@suspected_bug("BUG P8", "of 2 projects or vendors with the same name, only one can be selected, and nobody sees which")
@pytest.mark.parametrize("what", ["project", "vendor"])
def test_records_with_the_same_name_are_both_in_the_list(open_page, sim, what):
    sim.projects.append({"id": 13, "name": "INO-035 Test Job"})
    sim.vendors.append(sim.vendor(301, "Test Vendor"))
    page = open_page()
    if what == "vendor":
        page.other()
    options = page.box("Odoo Project" if what == "project" else "Select Vendor").options
    must(len(options) == 2, f"list: {options}")


@suspected_bug("BUG P9", "a glass or aluminium PO with a price of $0.00 gives no warning (the Other products PO does)")
@pytest.mark.parametrize("kind", ["glass", "aluminium"])
def test_a_price_of_zero_gives_a_warning(open_page, sim, kind):
    page = open_page()
    page = page.glass(price=0.0) if kind == "glass" else page.aluminium()
    must("price" in page.warnings().lower(), "no warning about the price")


@suspected_bug("BUG P10", "a name with < or & breaks the message on the Odoo order")
def test_special_letters_are_safe_in_the_odoo_message(open_page, sim):
    sim.vendors.append(sim.vendor(301, "Smith <b>& Sons"))
    open_page().other("Smith").other_line(0, "Freight", 1, 150).order()
    must("Smith &lt;b&gt;&amp; Sons" in sim.chat[0][1], "the name goes into the message as page code")


@suspected_bug("BUG P11", "with 2 people of the same first name, the app picks one as Buyer")
def test_the_app_does_not_guess_between_2_people(open_page, sim):
    sim.users += [{"id": 5, "name": "Jeremy One", "login": "j1@x.com"}, {"id": 6, "name": "Jeremy Two", "login": "j2@x.com"}]
    page = open_page().other().other_line(0, "Freight", 1, 150).type("Requisitioner", "Jeremy")
    order = page.order()
    must("user_id" not in order, f"Buyer = user {order.get('user_id')}")


@suspected_bug("BUG P12", "a vendor price whose end date has passed is still used")
def test_an_expired_vendor_price_is_not_used(open_page, sim):
    base = {"partner_id": [300, "Test Vendor"], "product_id": False, "product_tmpl_id": [5920, "Freight"], "min_qty": 0}
    sim.prices += [dict(base, id=10, price=9.0, date_start=False, date_end=False),
                   dict(base, id=11, price=5.0, date_start="2020-01-01", date_end="2020-12-31")]
    page = open_page().other().other_line(0, "Freight")
    must(page.number("Unit price 1").value == 9.0, f"price used: {page.number('Unit price 1').value} (ended in 2020)")


@suspected_bug("BUG P14", "one short Odoo problem stays on the page for up to 5 minutes, also after a reload")
def test_the_page_works_again_when_odoo_works_again(open_page, sim):
    sim.fail("project.project", "search_read")          # only one time
    page = open_page()
    assert "Could not load projects" in page.warnings()
    page.run()
    must("Could not load projects" not in page.warnings(), "the old error is still there")


# ---------------- the corrections of Dec 24 2026, in more detail ----------------
def test_an_old_document_cannot_be_downloaded(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150).generate()
    assert "oth_po_buf" in page.at.session_state
    page.set("Unit price 1", 200.0)
    assert "oth_po_buf" not in page.at.session_state and "Generate the .docx again" in page.warnings()
    assert "$200.00" in (page.order() and page.attached_text())                  # generate again, then it works


def test_the_same_order_again_only_after_a_yes(open_page, sim):
    page = open_page().other().other_line(0, "Freight", 1, 150)
    page.order()
    page.create()
    assert "Nothing was created" in page.warnings() and "P00077" in page.warnings()
    page.at.checkbox[0].check()
    page.run().create()
    assert len(sim.orders) == 2 and "P00078" in page.shown()
    page.create()                                                                # the yes was for one order only
    assert len(sim.orders) == 2 and "P00077, P00078" in page.warnings()


def test_another_person_cannot_make_the_same_order(open_page, sim):
    open_page().glass().order()
    page = open_page().glass().generate().create()
    assert len(sim.orders) == 1 and "P00077" in page.warnings()


def test_a_cancelled_order_or_another_total_is_not_the_same_order(open_page, sim):
    page = open_page().glass()
    page.order()
    page.set("Price per ft", 11.0).order()                                       # another price
    sim.orders[78]["state"] = "cancel"
    page.generate().create()
    assert len(sim.orders) == 3


def test_an_order_that_odoo_made_without_an_answer_is_found(open_page, sim):
    sim.fail("purchase.order", "create", "timeout_after")
    page = open_page().glass().generate().create()
    assert len(sim.orders) == 1 and "P00077" in page.shown() and not page.at.error and len(sim.attached) == 1


def test_an_unclear_order_is_looked_for_at_the_next_click(open_page, sim):
    sim.fail("purchase.order", "create", "timeout_after")
    page = open_page().glass().generate()
    look = sim._purchase_order__search_read
    answers = [[], []]                                                           # Odoo does not show it yet
    sim._purchase_order__search_read = lambda args, kw: answers.pop() if answers else look(args, kw)
    assert "not clear if Odoo has this order" in page.create().warnings()
    page.create()
    assert len(sim.orders) == 1 and "P00077" in page.warnings()


def test_a_tag_that_could_not_be_removed_is_shown(open_page, sim):
    page = open_page().other(project="INO-035 Test Job").other_line(0, "Gasket", 100, 1).generate()
    sim.fail("purchase.order.line", "write")
    page.create()
    assert "Do not create it again" in page.warnings() and "project tag is still on the stock lines" in page.warnings()


@pytest.mark.parametrize("price, qty", [(3.333333, 7), (0.005, 1000), (12.345, 3)])
def test_small_rounding_differences_are_still_the_same_order(price, qty):
    import odoo_rules as rules
    lines = [(0, 0, {"product_qty": qty, "price_unit": price})]
    assert rules.same_total(lines, round(qty * round(price, 2), 2)) and rules.same_total(lines, round(qty * price, 2))
    assert not rules.same_total(lines, qty * price + qty)
