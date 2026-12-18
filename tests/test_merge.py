"""الدمج بيطلّع كل بند بقيمه الصح — حتى من الملفات المتلخبطة."""
import re

import openpyxl
import pandas as pd
import pytest

from invoice_merger import schema, write_excel
from invoice_merger.__main__ import main as cli

NUMERIC = {"الفئة": "rate", "الكمية التعاقدية": "contract_qty",
           "الكميات - سابقة": "qty_prev", "الكميات - حالية": "qty_curr", "الكميات - إجمالية": "qty_total",
           "نسبة الانجاز - سابقة": "progress_prev", "نسبة الانجاز - حالية": "progress_curr",
           "نسبة الانجاز - إجمالية": "progress_total",
           "الإجمالي - سابقة": "amount_prev", "الإجمالي - حالية": "amount_curr", "الإجمالي - إجمالية": "amount_total"}


def _place(items):
    """(الملف، الشيت) من «مكان الملف»."""
    parts = items["مكان الملف"].str.extract(r"^(.*) › (.*) \(صف \d+\)$")
    return parts[0], parts[1]


def _aligned(truth, items):
    t = truth.copy()
    t["_order"] = range(len(t))
    m = items.copy()
    m["file"], m["sheet"] = _place(m)
    m["_order"] = range(len(m))
    t = t.sort_values(["file", "sheet", "_order"]).reset_index(drop=True)
    m = m.sort_values(["file", "sheet", "_order"]).reset_index(drop=True)
    return t, m


def test_every_item_is_found(messy):
    _, truth, res = messy
    assert len(res.items) == len(truth)
    assert res.stats["sheets"] == truth.groupby(["file", "sheet"]).ngroups
    assert list(res.items.columns) == schema.COLUMNS          # نفس الـ 41 عمود وبنفس الترتيب


@pytest.mark.parametrize("which", ["messy", "clean"])
def test_values_match_the_truth(which, request):
    _, truth, res = request.getfixturevalue(which)
    t, m = _aligned(truth, res.items)
    assert (m["file"] == t["file"]).all() and (m["sheet"] == t["sheet"]).all()
    for col, key in NUMERIC.items():
        assert m[col].astype(float).round(3).tolist() == pytest.approx(t[key].astype(float).round(3).tolist()), col
    assert (m["كود المشروع"] == t["project_code"]).all()
    assert (m["كود المقاول"] == t["contractor_code"]).all()
    assert (m["رقم المستخلص"] == t["number"]).all()
    assert (pd.to_datetime(m["تاريخ المستخلص"]).dt.date == t["date"]).all()
    assert (m["كود القسم"] == t["section"]).all()
    assert (m["اسم العنصر"] == t["element"]).all() and (m["نطاق الأعمال"] == t["scope"]).all()
    assert (m["بيان الاعمال"] == t["description"]).all()
    assert (m["الوحدة"] == t["unit"]).all() and m["كود الوحدة"].notna().all()


def test_mess_does_not_change_the_result(messy, clean):
    a, b = messy[2].items, clean[2].items
    cols = [c for c in schema.COLUMNS if c not in ("id", "مكان الملف", "اسم المقاول", "كود المقاول")]
    pd.testing.assert_frame_equal(a[cols].reset_index(drop=True), b[cols].reset_index(drop=True), check_dtype=False)


def test_taxes(messy):
    items = messy[2].items
    row = items.iloc[0]
    assert row["نسبة ضريبة الخصم"] == 0.01
    assert row["الصافي بعد الضريبة 1%"] == pytest.approx(row["الإجمالي - حالية"] * 0.99, abs=0.01)
    vat = items["ملاحظات الضرائب"] == "خاضع لضريبة القيمة المضافة"
    sub = items[vat & items["الإجمالي - حالية"].notna()]
    assert (sub["الاجمالي شامل ضريبة القيمة المضافة"] - sub["الإجمالي - حالية"] * 1.13).abs().max() < 0.01
    no = items[~vat & items["الإجمالي - حالية"].notna()]
    assert (no["الاجمالي شامل ضريبة القيمة المضافة"] - no["الصافي بعد الضريبة 1%"]).abs().max() < 0.01


def test_quality_report(messy):
    issues = messy[2].issues
    text = " | ".join(issues["التفاصيل"])
    assert "شيت فاضي" in text and "مش شيت «مستخلصات مقاولي الباطن»" in text
    assert "999999 مش موجود في ملف المقاولين" in text
    assert "اتجاب من الاسم" in text
    for fix in ("أرقام عربي", "رقم مكتوب كنص", "تاريخ مكتوب كنص", "تاريخ مكتوب كرقم"):
        assert fix in text, fix
    assert set(issues["النوع"]) <= {"اتخطّى", "اتصلّح", "محتاج مراجعة"}


def test_no_national_ids_in_the_output(messy):
    flat = messy[2].items.astype(str).to_numpy().ravel()
    assert not any(re.fullmatch(r"\d{14}", str(v)) for v in flat)


def test_excel_output_and_cli(messy, tmp_path):
    d, truth, res = messy
    out = tmp_path / "out.xlsx"
    write_excel(res.items, out)
    ws = openpyxl.load_workbook(out).active
    assert [c.value for c in ws[1]] == schema.COLUMNS and ws.sheet_view.rightToLeft and ws.max_row == len(truth) + 1
    out2, rep = tmp_path / "cli.xlsx", tmp_path / "issues.xlsx"
    assert cli([str(d / "المستخلصات"), "-r", str(d / "المقاولين.xlsx"), "-o", str(out2), "--issues", str(rep)]) == 0
    assert out2.exists() and rep.exists()
    assert cli([str(tmp_path / "missing")]) == 2
