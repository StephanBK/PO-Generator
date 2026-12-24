import pytest

import odoo_json2
from tests.fake_odoo import API_KEY, DB

from .appcode import load
from .page import Page
from .sim import PoSim


def install(monkeypatch, sim):
    import streamlit as st
    monkeypatch.setenv("ODOO_URL", "https://odoo.test")
    monkeypatch.setenv("ODOO_DB", DB)
    monkeypatch.setenv("ODOO_API_KEY", API_KEY)
    monkeypatch.setattr(odoo_json2.requests, "post", sim.post)
    st.cache_data.clear()
    return sim


@pytest.fixture
def sim(monkeypatch):
    return install(monkeypatch, PoSim())


@pytest.fixture
def sim_today(monkeypatch):
    """Odoo as it is today: the generic product "SWR Aluminium Extrusion" does not exist."""
    return install(monkeypatch, PoSim(hide_product_ids={910}))


@pytest.fixture
def open_page(sim):
    """Set the scene in `sim` first, then open the page: the app reads Odoo when it opens."""
    return lambda: Page(sim)


@pytest.fixture(scope="session")
def appcode():
    return load()
