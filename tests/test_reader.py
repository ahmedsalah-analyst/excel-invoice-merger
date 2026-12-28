"""قراءة أشكال رأس مختلفة، وتنضيف أشكال أرقام وتواريخ أكتر، والفحوصات ([checks])."""
import datetime as dt

import openpyxl
import pandas as pd
import pytest

from invoice_merger import merge_folder
from invoice_merger.clean import to_date, to_number
from invoice_merger.profile import ProfileError, load
from invoice_merger.text import matches

PROFILE = '''
name = "أوامر شراء"
[header]
po = { labels = ["رقم الأمر"], type = "int", required = true, column = "رقم الأمر" }
date = { labels = ["التاريخ"], type = "date", column = "التاريخ" }
supplier = { labels = ["المورد"], column = "المورد"%s }
[table]
anchor = ["الصنف"]
end = ["الإجمالي"]
[table.columns]
item = { labels = ["الصنف"], column = "الصنف" }
qty = { labels = ["الكمية"], type = "number", column = "الكمية" }
total = { labels = ["القيمة"], type = "number", column = "القيمة" }
[footer]
sum = { labels = ["الإجمالي"], type = "number", column = "الإجمالي" }
vat = { labels = ["الضريبة"], type = "number", column = "الضريبة" }
grand = { labels = ["الصافي"], type = "number", column = "الصافي" }
'''
CHECKS = '''
[checks]
doc_no = "po"
total = "grand"
plus = ["vat"]
line_total = "total"
'''


def _table(ws, top, rows, vat=14.0, grand=None):
    ws.cell(top, 1, "الصنف"), ws.cell(top, 2, "الكمية"), ws.cell(top, 3, "القيمة")
    for i, (item, qty, total) in enumerate(rows, 1):
        ws.cell(top + i, 1, item), ws.cell(top + i, 2, qty), ws.cell(top + i, 3, total)
    end = top + len(rows) + 1
    s = sum(t for *_, t in rows if isinstance(t, (int, float)))
    ws.cell(end, 1, "الإجمالي"), ws.cell(end, 2, s)
    ws.cell(end + 1, 1, "الضريبة"), ws.cell(end + 1, 2, vat)
    ws.cell(end + 2, 1, "الصافي"), ws.cell(end + 2, 2, s + vat if grand is None else grand)


def _write(path, sheets):
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, fill in sheets:
        fill(wb.create_sheet(title))
    wb.save(path)


def side(ws):                       # الكلمة وعلى يمينها القيمة
    ws["A1"], ws["B1"] = "رقم الأمر :", 101
    ws["A2"], ws["B2"] = "التاريخ :", "9 فبراير 2026"
    ws["A3"], ws["B3"] = "المورد :", "شركة النور"
    _table(ws, 5, [("أسمنت", 10, 1000.0), ("رمل", 2, 300.0)])


def inline(ws):                     # «الكلمة: القيمة» في نفس الخانة
    ws["A1"] = "رقم الأمر: 102"
    ws["A2"] = "التاريخ: 15-03-26"
    ws["A3"] = "المورد: مؤسسة الأمل"
    _table(ws, 5, [("حديد", 1, "1,250 ج.م")], grand=1264.0)


def below(ws):                      # صف كلمات وتحته صف القيم
    ws["A1"], ws["B1"], ws["C1"] = "رقم الأمر", "التاريخ", "المورد"
    ws["A2"], ws["B2"], ws["C2"] = 103, "2026-04-01", "شركة الصفا"
    _table(ws, 4, [("طوب", 5, 500.0), ("بلاط", "حوالي عشرة", 90.0)], grand=999.0)


def duplicate(ws):                  # نفس رقم أمر اتكتب في شيت تاني
    ws["A1"], ws["B1"] = "رقم الأمر", 101
    ws["A2"], ws["B2"] = "السادة", "شركة غريبة"        # كلمة مش في الإعدادات ← المورد من مكانه في النموذج
    _table(ws, 4, [("جبس", 3, 60.0)])


def notes(ws):
    ws["A1"] = "ملاحظات: التوريد على دفعتين"


@pytest.fixture(scope="module")
def merged(tmp_path_factory):
    root = tmp_path_factory.mktemp("po") / "اوامر"
    _write(root / "مورد 1.xlsx", [("side", side), ("inline", inline), ("notes", notes)])
    _write(root / "مورد 2.xlsx", [("below", below), ("dup", duplicate)])
    return merge_folder(root, profile=PROFILE % ', cell = "B2"' + CHECKS)


def _rows(res, sheet):
    return res.items[res.items["مكان الملف"].str.contains(f"› {sheet} ")]


def test_three_header_shapes_are_read(merged):
    for sheet, po, date, supplier in [("side", 101, dt.datetime(2026, 2, 9), "شركة النور"),
                                      ("inline", 102, dt.datetime(2026, 3, 15), "مؤسسة الأمل"),
                                      ("below", 103, dt.datetime(2026, 4, 1), "شركة الصفا")]:
        r = _rows(merged, sheet).iloc[0]
        assert (r["رقم الأمر"], r["التاريخ"], r["المورد"]) == (po, date, supplier), sheet
    assert _rows(merged, "inline")["القيمة"].tolist() == [1250.0]
    assert merged.stats["sheets"] == 4 and merged.stats["sheets_skipped"] == 1


def test_value_from_its_place_in_the_sample(merged):
    assert _rows(merged, "dup")["المورد"].iloc[0] == "شركة غريبة"
    assert "اتقرت من مكانها في النموذج" in " ".join(merged.issues["التفاصيل"])


def test_unreadable_values_need_review_not_fixed(merged):
    issues = merged.issues
    bad = issues[issues["التفاصيل"].str.contains("حوالي عشرة")]
    assert len(bad) == 1 and bad.iloc[0]["النوع"] == "محتاج مراجعة"
    assert "«الكمية»" in bad.iloc[0]["التفاصيل"] and bad.iloc[0]["المكان"].endswith("(صف 6)")
    assert not issues[issues["النوع"] == "اتصلّح"]["التفاصيل"].str.contains("مش رقم|مش تاريخ").any()


def test_checks_find_duplicates_and_wrong_totals(merged):
    check = merged.issues[merged.issues["النوع"] == "محتاج مراجعة"]
    dup = check[check["التفاصيل"].str.contains("متكرر")]
    assert len(dup) == 1 and "› dup" in dup.iloc[0]["المكان"] and "› side" in dup.iloc[0]["التفاصيل"]
    wrong = check[check["التفاصيل"].str.contains("الإجمالي المكتوب")]
    assert len(wrong) == 1 and "› below" in wrong.iloc[0]["المكان"] and "+ الضريبة" in wrong.iloc[0]["التفاصيل"]


def test_without_checks_nothing_extra_is_reported(tmp_path):
    root = tmp_path / "اوامر"
    _write(root / "م.xlsx", [("side", side), ("dup", duplicate)])
    res = merge_folder(root, profile=PROFILE % "")
    assert not res.issues["التفاصيل"].str.contains("متكرر|الإجمالي المكتوب").any()
    assert pd.isna(_rows(res, "dup")["المورد"].iloc[0])            # من غير cell: الخانة فاضية


@pytest.mark.parametrize("raw, value", [
    ("1,250 ج.م", 1250.0), ("EGP 1,250.5", 1250.5), ("$1,250", 1250.0), ("١٢٥٠ جنيه", 1250.0),
    ("(1,250)", -1250.0), (".5", 0.5), ("10 %", 0.1), ("12.", 12.0),
])
def test_more_number_shapes(raw, value):
    assert to_number(raw)[0] == value


def test_a_sentence_with_a_number_is_not_a_number():
    assert to_number("بحيرة رقم (3) — الواجهات")[0] is None
    assert to_number("12 to 15")[0] is None


@pytest.mark.parametrize("raw", ["9 فبراير 2026", "9-فبراير-26", "9 شباط، 2026", "09-02-26", "9 February 2026",
                                 "٩ فبراير ٢٠٢٦"])
def test_more_date_shapes(raw):
    assert to_date(raw)[0] == dt.datetime(2026, 2, 9)


def test_article_does_not_matter():
    assert matches("وحده", "الوحدة") and matches("الكميه", "كمية")
    assert not matches("الوحدة", "السعر")


@pytest.mark.parametrize("extra, word", [
    ('[checks]\ndoc_no = "x"', "doc_no"),
    ('[checks]\ntotal = "grand"', "line_total"),
    ('[checks]\ntotal = "grand"\nline_total = "total"\nplus = ["nope"]', "plus"),
])
def test_check_mistakes_are_explained(extra, word):
    with pytest.raises(ProfileError, match=word):
        load(PROFILE % "" + extra + "\n")


def test_bad_cell_is_explained():
    with pytest.raises(ProfileError, match="cell"):
        load(PROFILE % ', cell = "B"' + "\n")
