"""تنضيف الأرقام والتواريخ.

كل دالة بترجّع (القيمة، الإصلاح): الإصلاح نص قصير لو القيمة اتصلّحت (عشان تقرير الجودة)،
أو None لو كانت سليمة من الأول. القيمة اللي مش مفهومة بترجع None ومعاها إصلاح «مش مفهومة».
"""
from __future__ import annotations

import datetime as dt
import re

_ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_NUMBER = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)$")
_EXCEL_EPOCH = dt.datetime(1899, 12, 30)
_DATE_FORMATS = ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y", "%d.%m.%y",
                 "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M", "%d %B %Y", "%d %b %Y", "%B %d %Y", "%b %d %Y")
_DIGIT = re.compile(r"\d")

# أسامي الشهور (مصر والخليج + الشام) — بعد التطبيع: أ/إ ← ا، ة ← ه
_MONTHS = {
    "يناير": 1, "فبراير": 2, "مارس": 3, "ابريل": 4, "مايو": 5, "يونيو": 6, "يونيه": 6, "يوليو": 7, "يوليه": 7,
    "اغسطس": 8, "سبتمبر": 9, "اكتوبر": 10, "نوفمبر": 11, "ديسمبر": 12,
    "كانون الثاني": 1, "شباط": 2, "اذار": 3, "نيسان": 4, "ايار": 5, "حزيران": 6, "تموز": 7, "اب": 8,
    "ايلول": 9, "تشرين الاول": 10, "تشرين الثاني": 11, "كانون الاول": 12,
}
_MONTH_DATE = re.compile(r"^(\d{1,2})\s*[-/ ]?\s*(\D+?)\s*[-/ ,،]?\s*(\d{2}|\d{4})$")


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
    t, affix, negative = _strip_affix(t)
    if affix:
        fix = f"كلام جنب الرقم اتشال «{affix}»"
    t = t.replace("٬", "").replace(",", "").replace("٫", ".").replace(" ", "")
    if negative:
        t = "-" + t.lstrip("+-")
    pct = t.endswith("%")
    if pct:
        t = t[:-1]
    if not _NUMBER.match(t):
        return None, f"قيمة مش رقم: «{s}»"
    n = float(t)
    return (n / 100 if pct else n), fix


def _strip_affix(t: str):
    """«1,250 ج.م» / «EGP 1250» / «$1,250» / «(1,250)» ← (الرقم، الكلام اللي اتشال، سالب؟)."""
    digits = [m.start() for m in _DIGIT.finditer(t)]
    if not digits:
        return t, "", False
    i, j = digits[0], digits[-1] + 1
    while i > 0 and t[i - 1] in ".٫":
        i -= 1
    rest = t[j:].lstrip()
    if rest.startswith("%"):
        j = len(t) - len(rest) + 1
    head, body, tail = t[:i], t[i:j], t[j:]
    sign = ""
    if head.strip() in ("-", "+"):
        sign, head = head.strip(), ""
    negative = head.strip().endswith("(") and tail.strip().startswith(")")
    # حروف لازقة في الرقم = كود مش رقم («ITM-401»، «A12»، «12mm») — العملة بتبقى بمسافة أو رمز («$1,250»)
    if head and any(ch.isalpha() for ch in head) and not head[-1].isspace() and head[-1] not in "(":
        return t, "", False
    if tail and any(ch.isalpha() for ch in tail) and not tail[0].isspace() and tail[0] not in ")":
        return t, "", False
    head, tail = head.strip(" ()."), tail.strip(" ().")
    affix = head or tail
    # كلمة عملة أو وحدة قصيرة من ناحية واحدة بس («ج.م»، «EGP»، «$») — مش جملة فيها رقم («بحيرة رقم (3) — الواجهات»)
    if (head and tail) or len(affix) > 10 or len(affix.split()) > 2:
        return t, "", False
    return sign + body, affix, negative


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
    d = _month_name_date(s)
    if d:
        return d, "تاريخ باسم الشهر"
    return None, f"قيمة مش تاريخ: «{value}»"


def _month_name_date(s: str):
    """«9 فبراير 2026» / «9-فبراير-26» / «15 آذار، 2026» ← تاريخ."""
    from .text import normalize
    m = _MONTH_DATE.match(s.strip())
    if not m:
        return None
    month = _MONTHS.get(normalize(m.group(2)))
    if not month:
        return None
    year = int(m.group(3))
    if year < 100:
        year += 2000 if year < 69 else 1900
    try:
        return dt.datetime(year, month, int(m.group(1)))
    except ValueError:
        return None
