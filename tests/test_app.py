"""صفحات العرض بتشتغل من غير أخطاء (Streamlit AppTest — من غير متصفح)."""
import pytest
from streamlit.testing.v1 import AppTest

from conftest import ROOT


@pytest.mark.parametrize("page", ["dashboard", "quality"])
def test_pages_render(page):
    at = AppTest.from_file(str(ROOT / "app_pages" / f"{page}.py"), default_timeout=120).run()
    assert not at.exception
    assert len(at.metric) >= 4


def test_tool_merges_the_sample():
    at = AppTest.from_file(str(ROOT / "app_pages" / "tool.py"), default_timeout=180).run()
    assert not at.exception
    at.button[0].click().run()
    assert not at.exception
    values = {m.label: m.value for m in at.metric}
    assert values["مستخلصات"] == "219" and values["مقاولين"] == "23"
    assert "result" in at.session_state
