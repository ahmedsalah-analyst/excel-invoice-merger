"""ملف الإعدادات: الأداة بتقرا أي شكل من غير تعديل في الكود."""
import openpyxl
import pandas as pd
import pytest

from invoice_merger import merge_folder
from invoice_merger.__main__ import main as cli
from invoice_merger.profile import ProfileError, available, load
from make_invoices_sample import generate as make_invoices


@pytest.fixture(scope="module")
def invoices(tmp_path_factory):
    out = {}
    for messy in (True, False):
        d = tmp_path_factory.mktemp("inv")
        truth = make_invoices(d, seed=5, scale=0.5, messy=messy)
        out[messy] = (d, truth, merge_folder(d / "فواتير_مبيعات", d / "العملاء.xlsx", profile="فواتير_مبيعات"))
    return out


def test_builtin_profiles():
    names = available()
    assert {"مستخلصات مقاولي الباطن", "فواتير مبيعات"} <= set(names)
    p = load("فواتير_مبيعات")
    assert p.required == ("invoice_no", "date") and p.link["key"] == "customer_code"
    assert p.output_columns()[:3] == ["id", "الفرع", "رقم الفاتورة"] and p.output_columns()[-1] == "مكان الملف"


@pytest.mark.parametrize("messy", [True, False])
def test_invoices_match_the_truth(invoices, messy):
    _, truth, res = invoices[messy]
    items = res.items
    assert len(items) == len(truth) and res.stats["sheets"] == truth.groupby(["file", "sheet"]).ngroups
    m = items.assign(_f=items["مكان الملف"].str.extract(r"^(.*) › ")[0], _o=range(len(items)))
    t = truth.assign(_o=range(len(truth)))
    m = m.sort_values(["_f", "_o"]).reset_index(drop=True)
    t = t.sort_values(["file", "_o"]).reset_index(drop=True)
    for col, key in {"الكمية": "qty", "سعر الوحدة": "price", "الخصم": "discount", "القيمة": "total",
                     "إجمالي الفاتورة قبل الضريبة": "subtotal", "ضريبة القيمة المضافة": "vat",
                     "إجمالي الفاتورة": "grand"}.items():
        assert m[col].astype(float).round(3).tolist() == pytest.approx(t[key].astype(float).round(3).tolist()), col
    assert (m["رقم الفاتورة"].astype(int) == t["invoice_no"]).all()
    assert (pd.to_datetime(m["تاريخ الفاتورة"]).dt.date == t["date"]).all()
    assert (m["الصنف"] == t["item"]).all() and (m["الفرع"] == t["branch"]).all()


def test_mess_is_cleaned_and_reported(invoices):
    a, b = invoices[True][2].items, invoices[False][2].items
    cols = ["الكمية", "سعر الوحدة", "الخصم", "القيمة", "الصنف", "تاريخ الفاتورة", "رقم الفاتورة"]
    pd.testing.assert_frame_equal(a[cols], b[cols], check_dtype=False)
    text = " | ".join(invoices[True][2].issues["التفاصيل"])
    for word in ("أرقام عربي", "رقم مكتوب كنص", "تاريخ مكتوب كنص", "شيت فاضي", "اتجاب من الاسم",
                 "99999 مش موجود في الملف المرجعي", "مش شيت «فواتير مبيعات»"):
        assert word in text, word
    linked = a["اسم العميل (من ملف العملاء)"].notna().mean()
    assert linked > 0.9


def test_a_profile_written_from_scratch(tmp_path):
    """شكل جديد خالص (أوامر شراء) بملف إعدادات بس — من غير أي سطر كود."""
    folder = tmp_path / "اوامر" / "المورد أ"
    folder.mkdir(parents=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PO-7"
    ws["B2"], ws["D2"] = "رقم أمر الشراء", 7
    ws["B3"], ws["D3"] = "المورد:", "شركة الأمل"
    for c, h in enumerate(["البند", "الكمية", "السعر"], start=2):
        ws.cell(5, c, h)
    ws["B6"], ws["C6"], ws["D6"] = "كابل 3 مم", "١٠", "45.5"
    ws["B7"], ws["C7"], ws["D7"] = "مفتاح", 4, 30
    ws["B9"], ws["D9"] = "الإجمالي", 575
    wb.save(folder / "ملف.xlsx")
    toml = '''
name = "أوامر شراء"
[header]
po = { labels = ["رقم أمر الشراء"], type = "int", required = true, column = "رقم الأمر" }
supplier = { labels = ["المورد"], column = "المورد" }
[table]
anchor = ["البند"]
end = ["الإجمالي"]
[table.columns]
item = { labels = ["البند"], column = "البند" }
qty = { labels = ["الكمية"], type = "number", column = "الكمية" }
price = { labels = ["السعر"], type = "number", column = "السعر" }
[footer]
total = { labels = ["الإجمالي"], type = "number", column = "إجمالي الأمر" }
'''
    res = merge_folder(tmp_path / "اوامر", profile=toml)
    items = res.items
    assert list(items.columns) == ["id", "رقم الأمر", "المورد", "البند", "الكمية", "السعر", "إجمالي الأمر", "مكان الملف"]
    assert items["الكمية"].tolist() == [10.0, 4.0] and items["إجمالي الأمر"].tolist() == [575.0, 575.0]
    assert items["المورد"].iloc[0] == "شركة الأمل" and "أرقام عربي" in " ".join(res.issues["التفاصيل"])


@pytest.mark.parametrize("toml, word", [
    ("name='x'", "header"),
    ("[header]\na = { labels = ['أ'] }", "required"),
    ("[header]\na = { labels = ['أ'], required = true }", "table"),
    ("[header]\na = { labels = ['أ'], required = true }\n[table]\nanchor = ['ب']", "columns"),
    ("[header]\na = { labels = ['أ'], type = 'money', required = true }", "money"),
    ("[header]\na = { labels = [], required = true }", "labels"),
    ("[header\n", "TOML"),
])
def test_profile_mistakes_are_explained(toml, word):
    with pytest.raises(ProfileError, match=word):
        load(toml + "\n")


def test_cli_with_a_profile(invoices, tmp_path, capsys):
    d = invoices[True][0]
    out = tmp_path / "out.xlsx"
    assert cli([str(d / "فواتير_مبيعات"), "-p", "فواتير_مبيعات", "-r", str(d / "العملاء.xlsx"), "-o", str(out)]) == 0
    assert out.exists() and "فواتير مبيعات" in capsys.readouterr().out
    assert cli(["--profiles"]) == 0
    assert cli([str(d), "-p", "مش_موجود"]) == 2
