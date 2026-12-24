# Test suite for purchase orders: PO Generator

**State on Dec 24 2026: all tests are run, also in the Odoo test copy.** P1 to P5 are corrected and their tests pass.
The tests of the open bugs show as xfailed.
The expected numbers come from reading the code and from hand arithmetic.

Run (parts 1 to 5, no real Odoo, no network):

    pip install -r requirements-dev.txt
    python -m pytest tests/po_suite -rxXf

| Part | File | What it covers |
|---|---|---|
| 1 | `test_1_rules.py` | glass by area or pieces, profile match, vendor prices, project tag |
| 2 | `test_2_files.py` | cut list and optimizer files (good, old, broken), Word documents |
| 3 | `test_3_page.py` | the 3 PO types, clicked like a person; Odoo problems |
| 4 | `test_4_bugs.py` | bugs of the page |
| 5 | `test_5_copy_guard.py` | the lock against the live Odoo, the list of what to delete |
| 6 | `test_6_odoo_copy.py` | 3 orders in the real Odoo test copy |

Helpers: `sim.py` (simulated Odoo), `page.py` (clicks), `appcode.py` (single functions of app.py).

## Bugs (proven with the simulated Odoo on Dec 23 2026)

| No. | What goes wrong | State |
|---|---|---|
| P1 | Something changes after "Generate": the order gets the OLD Word file (old price or vendor) | **corrected Dec 24 2026** |
| P2 | A glass row with a quantity that cannot be read disappears with no message | **corrected Dec 24 2026** |
| P3 | A glass row with no area is accepted; Odoo gets no line for it, or the order fails | **corrected Dec 24 2026** |
| P4 | A second click on "Create Draft PO in Odoo" makes the order again | **corrected Dec 24 2026** |
| P5 | A step after the order fails: the page does not say that the order exists | **corrected Dec 24 2026** |
| P6 | Packaging, shipping, tax and other costs of a glass PO are not on the Odoo order | open |
| P7 | An aluminium line with quantity 0 still needs a product | open |
| P8 | 2 projects or vendors with the same name: only one can be selected | open |
| P9 | Glass and aluminium: no warning for a price of $0.00 | open |
| P10 | `<` or `&` in a name breaks the message on the Odoo order | open |
| P11 | 2 people with the same first name: the app picks one as Buyer | open |
| P12 | An expired vendor price is still used | open |
| P13 | Long quantities are rounded in the Products document (12,345.75 shows as 12345.8) | open |
| P14 | One short Odoo problem stays on the page for up to 5 minutes | open |
| P15 | Optimizer file with only-digit part numbers: the first 0 is lost, 03111 is written as 3111 on the PO | open |

## Decisions for Stephan (tests with the mark `decision` pin what the app does today)

- **5.** A 16 ft line gets the 20 ft stick when only that one has the profile number. No warning.
- **6.** A PO can be made with the number "INO-" only.

## How to read the result

| Result | Meaning |
|---|---|
| passed | The app does what the test says. |
| xfailed | A **suspected bug is proven**. The test says what should happen, and the app does something else. |
| failed | Look at it. Either a new bug, or a mistake in the test, or a suspected bug that is not there. |
| skipped | The Odoo test copy part is off. |

A suspected bug counts as proven only when its last check (`must`) fails. When a test breaks earlier, it shows
as **failed**. After a bug is fixed, its test shows as failed ("XPASS"): then remove its `suspected_bug` line.

## Part 6: the Odoo test copy (off by default)

Stephan, Dec 23 2026: "You can do everything that you want, as long as, in the end, you tell me what to delete."

1. Make a new copy of the Odoo database. The name must contain `test`, `sample`, `copy` or `staging`.
2. Make an API key in the copy. Put it in the environment, never in a file or a chat.
3. Set `PO_SUITE_ODOO_COPY=yes`, `PO_SUITE_ODOO_URL`, `PO_SUITE_ODOO_DB`, `PO_SUITE_ODOO_API_KEY`, and
   `PO_SUITE_REPORT_DIR` (a folder that stays, for the list of what to delete).
4. Run part 6 with `-s`, so that the place of the list is printed.

- `copy_guard.py` refuses the live Odoo (`inovues`), and each address or database that does not say it is a copy.
- Each record is written down when Odoo makes it. Result: `DELETE-LIST-<time>.md`, in the correct order to delete.
- The names of the records that the suite makes start with `00 PO-SUITE`.
- The computer that runs part 6 must be able to reach the Odoo address.
