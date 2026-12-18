"""تنضيف الأرقام والتواريخ.

كل دالة بترجّع (القيمة، الإصلاح): الإصلاح نص قصير لو القيمة اتصلّحت (عشان تقرير الجودة)،
أو None لو كانت سليمة من الأول. القيمة اللي مش مفهومة بترجع None ومعاها إصلاح «مش مفهومة».
"""
from __future__ import annotations

import datetime as dt
import re

_ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_NUMBER = re.compile(r"^[+-]?\d+(\.\d+)?$")
_EXCEL_EPOCH = dt.datetime(1899, 12, 30)
_DATE_FORMATS = ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y", "%d/%m/%y")


def to_number(value):
    """رقم (float) من أي شكل: 1250 / "1,250" / "١٢٥٠" / "١٬٢٥٠٫٥" / "90%" / " 12 "."""
    if value is None or isinstance(value, bool):
        return None, None
    if isinstance(value, (int, float)):
        return float(value), None
    s = str(value).strip()
    if not s:
        return None, None
    fix = "رقم مكتوب كنص"
    t = s.translate(_ARABIC_DIGITS)
    if t != s:
        fix = "أرقام عربي"
    t = t.replace("٬", "").replace(",", "").replace("٫", ".").replace(" ", "")
    pct = t.endswith("%")
    if pct:
        t = t[:-1]
    if not _NUMBER.match(t):
        return None, f"قيمة مش رقم: «{s}»"
    n = float(t)
    return (n / 100 if pct else n), fix


def to_int(value):
    n, fix = to_number(value)
    if n is None:
        return None, fix
    if n != int(n):
        return None, f"قيمة مش رقم صحيح: «{value}»"
    return int(n), fix


def to_date(value):
    """تاريخ (datetime) من: تاريخ Excel / رقم Excel التسلسلي / "13/08/2025" / "2025-08-13" / "١٣/٠٨/٢٠٢٥"."""
    if value is None:
        return None, None
    if isinstance(value, dt.datetime):
        return value, None
    if isinstance(value, dt.date):
        return dt.datetime(value.year, value.month, value.day), None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if 20000 <= value <= 80000:     # 1954 → 2119
            return _EXCEL_EPOCH + dt.timedelta(days=float(value)), "تاريخ مكتوب كرقم"
        return None, f"قيمة مش تاريخ: «{value}»"
    s = str(value).strip().translate(_ARABIC_DIGITS)
    if not s:
        return None, None
    for fmt in _DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, fmt), "تاريخ مكتوب كنص"
        except ValueError:
            continue
    return None, f"قيمة مش تاريخ: «{value}»"
