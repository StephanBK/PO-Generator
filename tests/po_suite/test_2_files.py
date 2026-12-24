"""Part 2: the files that go in (cut list, optimizer) and the Word document that comes out."""
import io
import math

import openpyxl
import pytest

from .helpers import must, suspected_bug
from .sim import GLASS_HEAD, docx_text, glass_file, optimizer_file

W1 = ("W1", "GL-1", "24 1/16", "48 1/16", 8.0, 5, 40.0)
W2 = ("W2", "GL-2", "30", "60", 12.5, 2, 25.0)
TOTALS = ("Totals", None, None, None, None, 7, 65.0)


# ---------------- glass file ----------------
def test_a_normal_glass_file(appcode):
    lines, err = appcode["parse_glass_file"](glass_file([W1, W2, TOTALS]))
    assert err is None and [(l["tag"], l["glass_type"], l["qty"], l["area_total"]) for l in lines] == \
        [("W1", "GL-1", 5, 40.0), ("W2", "GL-2", 2, 25.0)]
    assert lines[0]["size_str"] == '24 1/16" x 48 1/16"'


def test_an_older_file_with_the_header_in_another_row_and_no_glass_type(appcode):
    keep = [i for i, h in enumerate(GLASS_HEAD) if h != "Glass Type"]
    rows = [[r[i] for i in keep] for r in [W1] * 15 + [TOTALS]]
    lines, err = appcode["parse_glass_file"](glass_file(rows, blank_rows=3, head=[GLASS_HEAD[i] for i in keep]))
    assert err is None and len(lines) == 15 and {l["glass_type"] for l in lines} == {""}


def test_a_short_file_is_read_or_gives_an_error_but_is_never_silently_empty(appcode):
    lines, err = appcode["parse_glass_file"](glass_file([W1], blank_rows=0))
    assert lines or err


def test_numbers_that_are_text_are_read(appcode):
    row = list(W1)
    row[4:7] = ["8.0", "5", "40.0"]
    lines, err = appcode["parse_glass_file"](glass_file([row, W2]))
    assert err is None and [(l["qty"], l["area_total"]) for l in lines] == [(5, 40.0), (2, 25.0)]


def test_the_same_tag_2_times_stays_2_lines_and_quantity_zero_is_left_out(appcode):
    zero = list(W2)
    zero[5], zero[6] = 0, 0.0
    lines, _ = appcode["parse_glass_file"](glass_file([W1, W1, zero]))
    assert [l["tag"] for l in lines] == ["W1", "W1"]


@pytest.mark.parametrize("content", [b"", b"this is not Excel", glass_file([W1], sheet="Other")])
def test_a_wrong_file_gives_an_error_not_a_crash(appcode, content):
    lines, err = appcode["parse_glass_file"](content)
    assert lines == [] and err


# was BUG P2: a glass row with a quantity that cannot be read is dropped with no message: glass is missing on the PO
@pytest.mark.parametrize("qty", ["5 pcs", None, "five", 2.5, -1])
def test_a_row_that_cannot_be_read_is_reported(appcode, qty):
    bad = list(W2)
    bad[5] = qty
    lines, err = appcode["parse_glass_file"](glass_file([W1, bad]))
    assert "W1" in [l["tag"] for l in lines] or err
    must(err or len(lines) == 2, f"W2 disappeared: lines {[l['tag'] for l in lines]}, message {err!r}")


# was BUG P3: a glass row with no area is accepted: Odoo gets no line for it, or the order fails
@pytest.mark.parametrize("area", [None, 0.0])
def test_a_row_with_no_area_is_reported(appcode, area):
    bad = list(W2)
    bad[6] = area
    lines, err = appcode["parse_glass_file"](glass_file([W1, bad]))
    w2 = next((l for l in lines if l["tag"] == "W2"), None)
    must(err or (w2 and math.isfinite(w2["area_total"]) and w2["area_total"] > 0), f"accepted: {w2}")


def test_the_message_names_each_bad_row(appcode):
    bad, worse = list(W2), list(W1)
    bad[5], worse[0], worse[6] = "5 pcs", "W9", None
    lines, err = appcode["parse_glass_file"](glass_file([W1, bad, worse]))
    assert lines == [] and "row W2" in err and "5 pcs" in err and "row W9" in err and "area" in err and "row W1" not in err


def test_a_note_under_the_table_is_not_a_piece_of_glass(appcode):
    note = ("Check the sizes on site", None, None, None, None, None, None)
    lines, err = appcode["parse_glass_file"](glass_file([W1, TOTALS, note]))
    assert err is None and [l["tag"] for l in lines] == ["W1"]


# ---------------- optimizer file ----------------
def test_sticks_are_counted_per_profile_and_length(appcode):
    rows = [("03111-MF", 16.333, "a"), ("03111-MF", 16.333, "b"), ("03111-MF", 20.5, "c"), ("03210-MF", 20.5, "d")]
    lines, err = appcode["parse_optimizer_file"](optimizer_file(rows))
    assert err is None and [(l["profile"], l["length_ft"], l["qty"]) for l in lines] == \
        [("03111-MF", 16.333, 2), ("03111-MF", 20.5, 1), ("03210-MF", 20.5, 1)]
    assert lines[0]["length_in"] == 195.996                                      # 16.333 x 12


@suspected_bug("BUG P15", "when all part numbers in the file are only digits, the first 0 is lost: 03111 is written as 3111 on the PO")
def test_a_part_number_keeps_its_first_zero(appcode):
    content = optimizer_file([("03111", 16.0, "a"), ("03210", 20.5, "b")])
    cells = [r[0].value for r in openpyxl.load_workbook(io.BytesIO(content)).active.iter_rows()]
    assert "03111" in cells and "03210" in cells                                 # the file itself has the 0
    lines, err = appcode["parse_optimizer_file"](content)
    assert err is None and [l["qty"] for l in lines] == [1, 1]
    must([l["profile"] for l in lines] == ["03111", "03210"], f"the app reads {[l['profile'] for l in lines]}")


def test_rows_that_are_not_sticks_are_left_out(appcode):
    rows = [("03111", 16.0, "a"), (None, None, "more cuts"), ("TOTAL", "1 stick", None)]
    lines, err = appcode["parse_optimizer_file"](optimizer_file(rows))
    assert err is None and [(l["profile"], l["qty"]) for l in lines] == [("03111", 1)]


def test_a_profile_number_that_excel_made_a_number_still_finds_its_product(appcode):
    import odoo_rules as rules
    lines, _ = appcode["parse_optimizer_file"](optimizer_file([(3111, 16.0, "a"), (3111, 16.0, "b")]))
    assert len(lines) == 1 and lines[0]["qty"] == 2
    assert rules.match_product([{"id": 1, "default_code": "03111-MF"}], lines[0]["profile"])["id"] == 1


@pytest.mark.parametrize("content", [b"", b"no", optimizer_file([("03111", 16, "a")], title="SOMETHING ELSE"),
                                     optimizer_file([("03111", 16, "a")], head=("Part Number", "Length", "Cuts"))])
def test_a_wrong_optimizer_file_gives_an_error(appcode, content):
    lines, err = appcode["parse_optimizer_file"](content)
    assert lines == [] and err


def test_an_optimizer_file_with_no_sticks_gives_no_lines(appcode):
    assert appcode["parse_optimizer_file"](optimizer_file([]))[0] == []


# ---------------- the Word document ----------------
HEAD = dict(vendor_name="Smith & Sons <Glass>", vendor_contact="", vendor_email=False, vendor_address="1 Main St\n\nHouston",
            ship_to_lines=["Shop"], job_number="INO-777", job_location="", po_date="12/23/2026", po_number="INO-777",
            requisitioner="Stephan", shipped_via="Ground", fob_point="DAP", terms="30 Days")


def test_glass_document_adds_all_costs(appcode):
    line = {"description": "VIG", "size_str": '24" x 48"', "qty": 5, "area_each": 8.0, "area_total": 40.0}
    text = docx_text(appcode["generate_po_docx"](**HEAD, lead_time="01/06/2027", glass_lines=[line], price_per_sqft=10.0,
                     packaging_cost=2, shipping_cost=3, sales_tax=1, other_cost=4, logo_path=appcode["LOGO_PATH"]).getvalue())
    assert "$80.00" in text and "$400.00" in text                                # 8 x 10 each; 40 x 10 for 5
    assert "$410.00" in text                                                     # 400 + 1 + 2 + 3 + 4
    assert "Smith & Sons <Glass>" in text and "INO-777" in text and "False" not in text


def test_aluminium_document(appcode):
    line = {"profile": "03111", "length_in": 196.0, "qty": 3, "alloy": "6063-T6", "finish": "Mill", "lead_time": "3 weeks",
            "unit_price": 41.25, "tooling": "", "um": "Pc"}
    text = docx_text(appcode["generate_aluminum_po_docx"](**HEAD, al_lines=[line, dict(line, unit_price=0.0)]).getvalue())
    assert "$41.25" in text and "$123.75" in text and "03111" in text            # 3 x 41.25


def test_products_document(appcode):
    lines = [{"code": "", "name": "Gasket", "uom": "ft", "qty": 250, "unit_price": 0.5, "note": "black"}]
    text = docx_text(appcode["generate_products_po_docx"](**HEAD, lines=lines).getvalue())
    assert "Gasket\nblack" in text and "250" in text and "$0.50" in text and "$125.00" in text


@suspected_bug("BUG P13", "long quantities are rounded in the Products document: 12,345.75 shows as 12345.8")
def test_the_document_shows_the_exact_quantity(appcode):
    lines = [{"code": "X", "name": "Gasket", "uom": "ft", "qty": 12345.75, "unit_price": 1.0, "note": ""}]
    text = docx_text(appcode["generate_products_po_docx"](**HEAD, lines=lines).getvalue())
    assert "$12,345.75" in text                                                  # the total is right
    must("12345.75" in text.replace("$12,345.75", "").replace(",", ""), "the quantity column does not show 12345.75")
