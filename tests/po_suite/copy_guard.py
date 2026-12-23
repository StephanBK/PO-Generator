"""The lock on the live part of the suite, and the list of what to delete after a run.

The live part may write only to the Odoo TEST COPY. Stephan, Dec 23 2026: "You can do everything
that you want, as long as, in the end, you tell me what to delete."
"""
from __future__ import annotations

import json
import os
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

LIVE_NAMES = {"inovues"}
COPY_WORDS = ("test", "sample", "copy", "staging")
PREFIX = "00 PO-SUITE"                     # every record the suite makes starts with this, so it is easy to find
# Delete from top to bottom: an order must go before the vendor and the products it uses.
DELETE_ORDER = ["purchase.order", "stock.picking", "product.supplierinfo", "product.product", "res.partner",
                "project.task", "project.project"]
HOW = {"purchase.order": "Cancel, then Delete", "stock.picking": "Is cancelled with its order; nothing more to do",
       "product.supplierinfo": "Goes away with the product", "product.product": "Delete, or Archive when Odoo refuses",
       "res.partner": "Delete, or Archive when Odoo refuses", "project.project": "Delete",
       "project.task": "Goes away with the project"}


class NotATestCopy(RuntimeError):
    pass


def assert_test_copy(url: str, db: str) -> None:
    """Stops unless BOTH the address and the database name say that this is a copy."""
    parts = urlsplit(url or "")
    host = (parts.hostname or "").lower()
    name = (db or "").strip().lower()
    label = host.split(".")[0]
    if parts.scheme != "https" or not host.endswith(".odoo.com"):
        raise NotATestCopy(f"{url!r} is not an https address of odoo.com")
    if label in LIVE_NAMES or name in LIVE_NAMES:
        raise NotATestCopy(f"{url} / {db} is the LIVE Odoo. The suite never writes there.")
    for what, text in (("address", label), ("database name", name)):
        if not any(w in text for w in COPY_WORDS):
            raise NotATestCopy(f"the {what} {text!r} has none of the words {', '.join(COPY_WORDS)}")


class Recorder:
    """Writes down each record at the moment Odoo makes it, so the list is complete also when a test breaks."""

    def __init__(self, url: str, db: str, folder: Path, stamp: str | None = None):
        assert_test_copy(url, db)
        self.url, self.db, self.rows = url.rstrip("/"), db, []
        self.stamp = stamp or datetime.now().strftime("%Y%m%d-%H%M%S")
        folder.mkdir(parents=True, exist_ok=True)
        self.log = folder / f"created-{self.stamp}.jsonl"
        self.report = folder / f"DELETE-LIST-{self.stamp}.md"

    def add(self, model: str, ids, name: str = "") -> None:
        for i in ids if isinstance(ids, (list, tuple)) else [ids]:
            row = {"model": model, "id": i, "name": name}
            self.rows.append(row)
            with self.log.open("a") as f:
                f.write(json.dumps(row) + "\n")
        self.write_report()

    def write_report(self) -> None:
        out = ["# Delete these records in the Odoo test copy", "",
               f"Odoo: {self.url} (database `{self.db}`). Run: {self.stamp}.", "",
               "Work from top to bottom. Attachments and messages go away with their order. One order can be gone "
               "already: a test deletes it to check the Delete button.", ""]
        rows = [r for r in self.rows if r["model"] in DELETE_ORDER]
        for model in DELETE_ORDER:
            mine = [r for r in rows if r["model"] == model]
            if mine:
                out += [f"## {model}: {HOW[model]}", ""]
                out += [f"- [ ] {r['name'] or 'id ' + str(r['id'])}: {self.url}/web#id={r['id']}&model={model}&view_type=form"
                        for r in mine] + [""]
        other = [r for r in self.rows if r["model"] not in DELETE_ORDER and r["model"] not in ("ir.attachment",)]
        if other:
            out += ["## Other records: look at each one", ""] + [f"- [ ] {r['model']} id {r['id']} {r['name']}" for r in other]
        self.report.write_text("\n".join(out) + "\n")


def settings() -> tuple[str, str, str]:
    """Own variable names, so the live key of the app (ODOO_API_KEY) can never be used by mistake."""
    return tuple(os.environ.get(k, "").strip() for k in ("PO_SUITE_ODOO_URL", "PO_SUITE_ODOO_DB", "PO_SUITE_ODOO_API_KEY"))


def switched_on() -> bool:
    return os.environ.get("PO_SUITE_ODOO_COPY", "").strip().lower() == "yes"
