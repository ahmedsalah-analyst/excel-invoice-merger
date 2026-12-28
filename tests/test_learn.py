"""ملف الإعدادات من شيت نموذج: الكشف ← العلامات ← TOML ← الدمج ← الرجوع من ملف محفوظ."""
import datetime as dt

import openpyxl
import pytest

from invoice_merger import merge_folder
from invoice_merger.learn import detect, guess_type, restore, to_toml
from invoice_merger.profile import load
from test_reader import _write, below, inline, notes, side


def _sheet(fill):
    wb = openpyxl.Workbook()
    ws = wb.active
    fill(ws)
    return ws


def _by_label(d):
    return {c.label: c for c in d.all}


@pytest.mark.parametrize("fill, where, cells", [(side, "right", ["B1", "B2", "B3"]),
                                                (inline, "inline", [None, None, None]),
                                                (below, "below", ["A2", "B2", "C2"])])
def test_header_shapes_are_detected(fill, where, cells):
    d = detect(_sheet(fill))
    assert [c.label for c in d.header] == ["رقم الأمر", "التاريخ", "المورد"]
    assert [c.where for c in d.header] == [where] * 3 and [c.cell for c in d.header] == cells
    assert [c.type for c in d.header] == ["int", "date", "text"]
    assert [c.required for c in d.header] == [True, True, False]          # رقم المستند + التاريخ
    assert [c.label for c in d.columns] == ["الصنف", "الكمية", "القيمة"]
    assert [c.type for c in d.columns] == ["text", "number", "number"]
    assert [c.label for c in d.footer] == ["الإجمالي", "الضريبة", "الصافي"]


def test_notes_sheet_has_no_table():
    d = detect(_sheet(notes))
    assert d.table_row is None and not d.columns


@pytest.mark.parametrize("values, label, part, kind", [
    (["5%", 0.05, 0], "الخصم", "column", "percent"), ([0.1, 0.05], "نسبة الخصم", "column", "percent"),
    ([12, 45], "السعر", "column", "number"), ([4004], "رقم الأمر", "header", "int"),
    (["0233456789"], "تليفون", "header", "text"), (["ITM-401", "ITM-7"], "الكود", "column", "text"),
    ([dt.datetime(2026, 1, 1), "9 فبراير 2026"], "التاريخ", "header", "date"), ([None], "تاريخ التسليم", "header", "date"),
])
def test_types_are_guessed(values, label, part, kind):
    assert guess_type(values, label, part) == kind


def test_marks_become_a_profile_that_reads_every_shape(tmp_path):
    root = tmp_path / "اوامر"
    _write(root / "م1.xlsx", [("side", side), ("inline", inline), ("notes", notes)])
    _write(root / "م2.xlsx", [("below", below)])
    d = detect(_sheet(side))
    by = _by_label(d)
    by["الكمية"].name = "الكمية المطلوبة"
    by["الضريبة"].use = False
    d.checks = {"doc_no": by["رقم الأمر"].key, "total": by["الصافي"].key, "plus": (by["الضريبة"].key,),
                "line_total": by["القيمة"].key}
    text = to_toml(d, "أوامر", "م1 › side")
    p = load(text)
    assert p.required == (by["رقم الأمر"].key, by["التاريخ"].key) and p.header[by["رقم الأمر"].key].cell == "B1"
    assert p.footer[by["الضريبة"].key].column is None                 # بتتقري للفحص بس
    res = merge_folder(root, profile=text)
    assert res.stats["sheets"] == 3 and res.stats["sheets_skipped"] == 1
    assert "الكمية المطلوبة" in res.items.columns and "الضريبة" not in res.items.columns
    assert sorted(res.items["رقم الأمر"].unique()) == [101, 102, 103]
    assert res.issues["التفاصيل"].str.contains("الإجمالي المكتوب").sum() == 1      # الشيت «below» بس


def test_saved_profile_restores_the_marks():
    d = detect(_sheet(side))
    by = _by_label(d)
    by["المورد"].extra = ["السادة"]
    by["المورد"].required = True
    by["الصنف"].use = False
    d.checks = {"doc_no": by["رقم الأمر"].key}
    text = to_toml(d, "أوامر")
    again = restore(detect(_sheet(side)), text)
    assert to_toml(again, "أوامر") == text
    b2 = _by_label(again)
    assert b2["المورد"].extra == ["السادة"] and b2["المورد"].required and not b2["الصنف"].use


def test_clicked_cell_takes_the_label_next_to_it():
    d = detect(_sheet(side))
    c = d.add_cell(2, 1)                                   # B3 = «شركة النور»، وجنبها «المورد :»
    assert (c.part, c.label, c.value, c.cell) == ("header", "المورد", "شركة النور", "B3")
    f = d.add_cell(d.last_row + 1, 1)                      # تحت الجدول
    assert f.part == "footer" and f.label == "الإجمالي"


def test_output_names_never_collide():
    d = detect(_sheet(side))
    by = _by_label(d)
    by["الصافي"].name = "القيمة"                            # نفس اسم عمود في الجدول
    text = to_toml(d)
    p = load(text)
    names = p.output_columns()
    assert len(names) == len(set(names)) and "القيمة 2" in names
