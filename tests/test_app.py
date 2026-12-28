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


def _sales_zip() -> bytes:
    import io
    import zipfile
    folder = ROOT / "sample_data" / "فواتير_مبيعات"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for f in sorted(folder.rglob("*.xlsx")):
            z.write(f, f.relative_to(folder).as_posix())
    return buf.getvalue()


def _model_app():
    at = AppTest.from_file(str(PAGES / "tool.py"), default_timeout=240).run()
    at.selectbox[0].select_index(len(at.selectbox[0].options) - 1).run()
    assert not at.exception and at.selectbox[0].value.startswith("من ملف نموذج")
    assert "ملف إعدادات خاص بيك (TOML)" not in at.selectbox[0].options         # الاختيار القديم اتشال
    at.file_uploader[0].upload("فواتير.zip", _sales_zip(), "application/zip").run()
    assert not at.exception and not at.error
    return at


def test_model_sheet_learns_the_layout():
    """من ملف نموذج: zip ← شيت نموذج ← «جرّب» ← «اجمع» — من غير ولا علامة: نفس نتيجة الإعدادات الجاهزة."""
    at = _model_app()
    next(b for b in at.button if b.label == "جرّب على النموذج").click().run()
    assert not at.exception and at.success[0].value.startswith("الشيت النموذج اتحوّل")
    next(b for b in at.button if b.label.startswith("اجمع")).click().run()
    assert not at.exception
    values = {m.label: m.value for m in at.metric}
    assert values["شيتات"] == "173" and values["سطور"] == "1,274"
    assert at.session_state["result"][2]["profile_spec"].startswith("# ملف إعدادات اتعمل من شيت نموذج")


def test_saved_settings_bring_the_marks_back():
    at = _model_app()
    saved = (ROOT / "profiles" / "فواتير_مبيعات.toml").read_bytes()
    at.file_uploader[2].upload("فواتير.toml", saved, "text/plain").run()
    assert not at.exception and not at.error
    checks = {s.label: s.value for s in at.selectbox}
    assert checks["رقم المستند"] and checks["الإجمالي"] and checks["عمود قيمة الصنف"]   # [checks] رجعت
    next(b for b in at.button if b.label.startswith("اجمع")).click().run()
    assert {m.label: m.value for m in at.metric}["شيتات"] == "173"
