import datetime as dt

import pytest

from invoice_merger.clean import to_date, to_int, to_number
from invoice_merger.text import best_match, matches, normalize


@pytest.mark.parametrize("raw, value, fixed", [
    (1250, 1250.0, False), (12.5, 12.5, False), ("1,250.50", 1250.5, True), ("١٢٥٠", 1250.0, True),
    ("١٬٢٥٠٫٥", 1250.5, True), ("90%", 0.9, True), (" 12 ", 12.0, True), (None, None, False), ("", None, False),
])
def test_numbers(raw, value, fixed):
    v, fix = to_number(raw)
    assert v == value and bool(fix) == fixed


def test_not_a_number_is_reported():
    v, fix = to_number("حوالي عشرة")
    assert v is None and "مش رقم" in fix
    assert to_int("12.5")[0] is None and to_int("١٢")[0] == 12


@pytest.mark.parametrize("raw", [dt.datetime(2025, 8, 13), dt.date(2025, 8, 13), "13/08/2025", "2025-08-13",
                                 "١٣/٠٨/٢٠٢٥", 45882])
def test_dates(raw):
    assert to_date(raw)[0] == dt.datetime(2025, 8, 13)


def test_bad_date_is_reported():
    v, fix = to_date("بكرة")
    assert v is None and "مش تاريخ" in fix


def test_arabic_spelling_variants_match():
    assert normalize("أسم المشروع :") == normalize("اسم المشروع")
    assert matches("قيمه التعاقد", "قيمة التعاقد")
    assert matches("الأعمال الإضافية :", "الاعمال الاضافية")
    assert not matches("رقم العقد", "رقم المستخلص")
    assert not matches("إجمالى الأعمال التعاقدية", "إجمالى أعمال المستخلص")      # إجمالي قسم ≠ ذيل المستخلص
    assert best_match("مؤسسه  الريادة للمقاولات", {1: "مؤسسة الريادة للمقاولات", 2: "شركة الأفق"})[0] == 1
