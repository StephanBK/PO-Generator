"""Part 5: the lock itself. The live part must never reach the live Odoo, and must list what it makes."""
import json

import pytest

from .copy_guard import NotATestCopy, Recorder, assert_test_copy


@pytest.mark.parametrize("url, db", [
    ("https://inovues.odoo.com", "inovues"),                # live
    ("https://inovues.odoo.com/", "inovues-test"),          # live address with the name of a copy
    ("https://inovues-test.odoo.com", "inovues"),           # address of a copy with the live database
    ("https://INOVUES.odoo.com", "INOVUES"),
    ("https://other.odoo.com", "other"),                    # does not say that it is a copy
    ("http://inovues-test.odoo.com", "inovues-test"),       # not encrypted
    ("https://inovues-test.example.com", "inovues-test"),   # not Odoo
    ("https://inovues.odoo.com/test", "test"),              # the word is only in the path
    ("", ""), (None, None)])
def test_everything_that_is_not_clearly_a_copy_is_refused(url, db, tmp_path):
    with pytest.raises(NotATestCopy):
        assert_test_copy(url, db)
    with pytest.raises(NotATestCopy):
        Recorder(url, db, tmp_path)


def test_the_known_copies_are_allowed():
    assert_test_copy("https://inovues-test.odoo.com", "inovues-test")
    assert_test_copy("https://inovues-sample.odoo.com/", "inovues-sample")


def test_the_delete_list_is_complete_and_in_a_safe_order(tmp_path):
    rec = Recorder("https://inovues-test.odoo.com", "inovues-test", tmp_path, "S1")
    rec.add("project.project", [5], "00 PO-SUITE job")
    rec.add("res.partner", [6], "00 PO-SUITE vendor")
    rec.add("purchase.order", [7, 8])
    rec.add("some.model", 9, "surprise")
    text = rec.report.read_text()
    assert text.index("purchase.order") < text.index("res.partner") < text.index("project.project")
    assert all(f"id={i}&" in text for i in (5, 6, 7, 8)) and "some.model id 9 surprise" in text
    assert [json.loads(x)["id"] for x in rec.log.read_text().splitlines()] == [5, 6, 7, 8, 9]
