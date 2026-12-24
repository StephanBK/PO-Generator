"""What a person does on the PO Generator page."""
from streamlit.testing.v1 import AppTest

from .appcode import APP
from .sim import docx_text


class Page:
    def __init__(self, sim):
        self.sim = sim
        self.at = AppTest.from_file(str(APP), default_timeout=60).run()
        self.ok()

    def ok(self):
        assert not self.at.exception, [e.value for e in self.at.exception]
        return self

    def run(self):
        self.at.run()
        return self.ok()

    # ---------------- find things ----------------
    def box(self, label):
        return next(b for b in self.at.selectbox if str(b.label).startswith(label))

    def number(self, label):
        return next(n for n in self.at.number_input if str(n.label).startswith(label))

    def text(self, label):
        return next(t for t in self.at.text_input if str(t.label).startswith(label))

    def button(self, label):
        return next(b for b in self.at.button if label in str(b.label))

    def shown(self) -> str:
        parts = [self.at.error, self.at.warning, self.at.success, self.at.info, self.at.caption, self.at.markdown]
        return "\n".join(str(e.value) for group in parts for e in group)

    def warnings(self) -> str:
        return "\n".join(str(e.value) for group in (self.at.error, self.at.warning) for e in group)

    # ---------------- do things ----------------
    def pick(self, label, contains):
        box = self.box(label)
        box.select(next(o for o in box.options if contains in o))
        return self.run()

    def set(self, label, value):
        self.number(label).set_value(value)
        return self.run()

    def type(self, label, value):
        self.text(label).set_value(value)
        return self.run()

    def glass(self, price=10.0, project="INO-035 Test Job", vendor="Test Vendor"):
        self.pick("Odoo Project", project).pick("Select Glass file", "Glass").pick("Select Vendor", vendor)
        return self.set("Price per ft", price)

    def aluminium(self, project="INO-035 Test Job", vendor="Test Vendor"):
        self.at.radio[0].set_value("Aluminium PO")
        self.run().pick("Odoo Project", project).pick("Select cutting_list file", "cutting_list")
        return self.pick("Select Vendor", vendor)

    def al(self, kind):
        """The widgets of one column of the aluminium table: prod, price, qty."""
        group = self.at.selectbox if kind == "prod" else self.at.number_input
        return [w for w in group if str(w.key or "").startswith(f"al_{kind}_")]

    def al_pick(self, i, contains):
        box = self.al("prod")[i]
        box.select(next(o for o in box.options if contains in o))
        return self.run()

    def al_set(self, kind, i, value):
        self.al(kind)[i].set_value(value)
        return self.run()

    def other(self, vendor="Test Vendor", project=None):
        self.at.radio[0].set_value("Other products PO")
        self.run()
        if project:
            self.pick("Odoo Project", project)
        return self.pick("Select Vendor", vendor)

    def other_line(self, i, product, qty=None, price=None):
        self.pick(f"Product {i + 1}", product)
        if qty is not None:
            self.set(f"Qty {i + 1}", float(qty))
        if price is not None:
            self.set(f"Unit price {i + 1}", float(price))
        return self

    def generate(self):
        self.button("(.docx)").click()
        return self.run()

    def create(self):
        self.button("Create Draft PO in Odoo").click()
        return self.run()

    def order(self):
        """Generate, create, and give back the order as Odoo has it."""
        before = len(self.sim.orders)
        self.generate().create()
        assert not self.at.error, [e.value for e in self.at.error]
        assert len(self.sim.orders) == before + 1
        return list(self.sim.orders.values())[-1]

    def attached_text(self, n=-1) -> str:
        import base64
        return docx_text(base64.b64decode(self.sim.attached[n]["datas"]))
