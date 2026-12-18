"""صفحات العرض بتشتغل من غير أخطاء (Streamlit AppTest — من غير متصفح)."""
import pytest
from streamlit.testing.v1 import AppTest

from conftest import ROOT
from invoice_merger import merge_folder

PAGES = ROOT / "app_pages"


@pytest.mark.parametrize("page", ["dashboard", "quality"])
def test_pages_render(page):
    at = AppTest.from_file(str(PAGES / f"{page}.py"), default_timeout=120).run()
    assert not at.exception
    assert len(at.metric) >= 4


def test_tool_merges_the_certificates_sample():
    at = AppTest.from_file(str(PAGES / "tool.py"), default_timeout=180).run()
    assert not at.exception
    at.button[0].click().run()
    assert not at.exception
    values = {m.label: m.value for m in at.metric}
    assert values["شيتات"] == "219" and values["ملفات"] == "41"
    assert "result" in at.session_state


def test_tool_with_the_invoices_profile():
    at = AppTest.from_file(str(PAGES / "tool.py"), default_timeout=180).run()
    at.selectbox[0].select("فواتير مبيعات").run()
    assert not at.exception
    at.button[0].click().run()
    assert not at.exception
    values = {m.label: m.value for m in at.metric}
    assert values["شيتات"] == "173" and values["سطور"] == "1,274"


def test_dashboard_explores_any_profile():
    res = merge_folder(ROOT / "sample_data" / "فواتير_مبيعات", ROOT / "sample_data" / "العملاء.xlsx",
                       profile="فواتير_مبيعات")
    res.stats["profile_spec"] = str(ROOT / "profiles" / "فواتير_مبيعات.toml")
    at = AppTest.from_file(str(PAGES / "dashboard.py"), default_timeout=120)
    at.session_state["result"] = (res.items, res.issues, res.stats, "فواتير")
    at.run()
    assert not at.exception
    labels = [m.label for m in at.metric]
    assert labels[0].startswith("مجموع") and "سطور" in labels
