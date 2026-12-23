"""Part 1: the rules in odoo_rules.py. Pure functions: no page, no Odoo."""
import random

import pytest

import odoo_rules as rules

from .helpers import decision

AREA = {"id": 901, "name": "GLASS VIG", "uom_name": "ft²"}
PIECES = {"id": 902, "name": "GLASS MONO", "uom_name": "Units"}


# ---------------- glass: area or pieces ----------------
def test_area_and_pieces_give_the_same_money_for_500_random_lines():
    rnd = random.Random(20261223)
    for n in range(500):
        qty, area, price = rnd.randint(1, 400), round(rnd.uniform(0.5, 9000), 2), round(rnd.uniform(0.01, 90), 2)
        line = {"qty": qty, "area_total": area, "product_id": 901}
        a = rules.build_order_lines("Glass", [line], price, {901: AREA}, None)
        b = rules.build_order_lines("Glass", [dict(line, product_id=902)], price, {902: PIECES}, None)
        want = area * price
        assert a[0][2]["product_qty"] == area and b[0][2]["product_qty"] == qty
        # the price of one piece is rounded to 6 digits: at most 400 x 0.0000005 = $0.0002 for a line
        assert abs(rules.order_total(a) - want) < 0.005 and abs(rules.order_total(b) - want) < 0.005, n


@pytest.mark.parametrize("unit, area", [("ft²", True), ("FT2", True), (" sq ft ", True), ("m²", True), ("ft", False),
                                        ("Units", False), ("", False), (None, False)])
def test_area_units(unit, area):
    assert rules.is_area_unit(unit) is area


def test_lines_with_no_quantity_are_left_out_and_the_others_stay():
    lines = [{"product_id": 1, "qty": q, "unit_price": 2.0} for q in (0, None, -4, 3, 0.25)]
    assert [l[2]["product_qty"] for l in rules.build_order_lines(rules.OTHER, lines, None, {}, None)] == [3, 0.25]
    assert rules.build_order_lines(rules.OTHER, [], None, {}, None) == [] and rules.order_total([]) == 0


def test_the_line_text_has_what_the_vendor_needs():
    glass = rules.line_description("Glass", {"description": "10mm VIG", "tag": "W1", "size_str": '24" x 48"', "qty": 5, "area_total": 40})
    assert glass.split("\n") == ["10mm VIG", 'W1 24" x 48"', "Area: 40.000 ft²  |  Pieces: 5"]
    no_text = rules.line_description("Glass", {"description": "", "tag": "W1", "size_str": "", "qty": 5, "area_total": 40})
    assert no_text.startswith("W1\n")                                            # no empty first line
    al = rules.line_description("Aluminium", {"profile": "03111", "length_in": 196, "alloy": "6063-T6", "finish": "", "qty": 3})
    assert al.split("\n") == ['03111: 196" extrusion', "6063-T6", "Pieces: 3"]
    assert rules.line_description(rules.OTHER, {"product_label": "Gasket", "note": "  "}) == "Gasket"


# ---------------- which product fits a profile number ----------------
CODES = [{"id": i, "default_code": c} for i, c in enumerate(
    ["03111-BA", "03111-MF", "03210-CA", "03004BA", "X-04001-Z", None, "", "  "], 1)]


@pytest.mark.parametrize("profile, ids", [
    ("03111", [1, 2]), ("03111-mf", [2]), (" 03111-MF ", [2]), ("03210", [3]), ("03004", [4]), ("04001", [5]),
    ("SWR-IG-03210", [3]), ("SWR-IG-03111", [1, 2]), ("3111", [1, 2]),           # Excel removed the first 0
    ("3210.0", [3]),                                                             # Excel made it a number
    ("99999", []), ("", []), (None, []), ("   ", []), ("SWR", [])])
def test_products_that_fit_a_profile(profile, ids):
    assert [p["id"] for p in rules.match_candidates(CODES, profile)] == ids


def test_the_app_never_guesses_between_2_products():
    assert rules.match_product(CODES, "03111") is None and rules.match_product(CODES, "03210")["id"] == 3


@decision
def test_today_the_stick_length_is_not_compared():
    # DECISION 5: a 16 ft line gets the 20 ft 6 in product, with no warning, when only that one has the number
    products = [{"id": 1, "default_code": "03210-CA", "name": "Aluminum Profile 03210 CA, 20 ft 6 in"}]
    assert rules.match_product(products, "03210")["id"] == 1


@pytest.mark.parametrize("name, po_type, generic", [
    ("SWR Glass Panel", "Glass", True), ("swr glass panel (old)", "Glass", True), ("GLASS VIG", "Glass", False),
    ("SWR Glass Panel", "Aluminium", False), ("SWR Glass Panel", rules.OTHER, False), (None, "Glass", False)])
def test_the_generic_product(name, po_type, generic):
    assert rules.is_generic({"name": name}, po_type) is generic


# ---------------- vendor prices ----------------
@pytest.mark.parametrize("qty, price", [(0, 0.5), (1, 0.5), (99, 0.5), (100, 0.5), (999.99, 0.5), (1000, 0.4), (1e6, 0.4)])
def test_quantity_breaks_at_and_next_to_each_limit(qty, price):
    lines = [{"price": 0.4, "min_qty": 1000}, {"price": 0.5, "min_qty": 100}]    # not in order, on purpose
    assert rules.vendor_price(lines, qty) == (price, 100)


def test_strange_price_lines():
    assert rules.vendor_price(None, 5) == (None, None)
    assert rules.vendor_price([{"price": None, "min_qty": 1}], 5) == (None, None)
    assert rules.vendor_price([{"price": 3, "min_qty": None}], None) == (3.0, 0)
    assert rules.vendor_price([{"price": 0, "min_qty": 0}], 5) == (0.0, 0)       # $0.00 in Odoo is not "no price"


def test_prices_of_2_vendors_never_mix():
    products = [{"id": 1, "tmpl_id": 10}, {"id": 2, "tmpl_id": 10}, {"id": 3, "tmpl_id": None}]
    rows = [{"partner_id": [7, "A"], "product_id": [1, "x"], "product_tmpl_id": [10, "T"], "price": 1},
            {"partner_id": [7, "A"], "product_id": False, "product_tmpl_id": [10, "T"], "price": 2},
            {"partner_id": [8, "B"], "product_id": False, "product_tmpl_id": [10, "T"], "price": 9},
            {"partner_id": 7, "product_id": False, "product_tmpl_id": [555, "gone"], "price": 5},
            {"partner_id": False, "product_id": [1, "x"], "product_tmpl_id": [10, "T"], "price": 0}]
    got = rules.vendor_lines_by_product(rows, 7, products)
    assert {k: [l["price"] for l in v] for k, v in got.items()} == {1: [1, 2], 2: [2]}
    assert rules.vendor_lines_by_product([], 7, products) == {}


def test_the_vendor_products_come_first_and_none_is_lost():
    products = [{"id": i} for i in range(6)]
    out = rules.vendor_first(products, {4: [1], 1: [1]})
    assert [p["id"] for p in out] == [1, 4, 0, 2, 3, 5] and "of_vendor" not in products[0]


# ---------------- rule 3: the project tag ----------------
def test_rule_3_edge_cases():
    tag = {"11": 100}
    rows = [{"id": 1, "product_id": [5, "a"], "analytic_distribution": tag}, {"id": 2, "product_id": 5, "analytic_distribution": tag},
            {"id": 3, "product_id": [5, "a"], "analytic_distribution": {}}, {"id": 4, "product_id": [77, "?"], "analytic_distribution": tag},
            {"id": 5, "product_id": [], "analytic_distribution": tag}]
    assert rules.line_ids_to_clear(rows, {5: True}) == [1, 2]                    # 77 is unknown: leave it, do not guess
