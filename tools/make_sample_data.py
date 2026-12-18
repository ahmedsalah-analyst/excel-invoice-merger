"""مولّد بيانات وهمية بنفس شكل وحجم مستخلصات مقاولي الباطن الحقيقية.

    python tools/make_sample_data.py [الفولدر] [--scale 1.0] [--seed 7] [--clean]

بيعمل:
  <الفولدر>/المستخلصات/<كود - اسم المشروع>/مستخلص مقاول - (…) - (…) -(…).xlsx
      كل ملف = مقاول في مشروع، وكل شيت (Invoice.01، Invoice.02…) = مستخلص.
  <الفولدر>/المقاولين.xlsx  — شيت «المقاولين» (كود، اسم، تخصص) + شيت «النشاط».

كل الأسماء والأرقام القومية والمبالغ مخترعة. الحجم على scale=1: 3 مشاريع، 23 مقاول،
~219 مستخلص، ~5,300 بند (زي الجدول الحقيقي). ومن غير --clean، كام ملف بيبقى فيهم «لخبطة»
واقعية مقصودة (صفوف متزقّة، إملاء مختلف، أرقام عربي، أرقام وتواريخ مكتوبة كنص، شيت فاضي،
كود مقاول ناقص أو غلط…) عشان أداة الدمج تبيّن إنها بتنضّفها.

generate() بترجّع كمان «الحقيقة» (DataFrame بالقيم الصح لكل بند) — الاختبارات بتقارن بيها.
"""
from __future__ import annotations

import argparse
import datetime as dt
import random
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

COMPANY = "شركة المثال للإنشاءات"
PROJECTS = [  # (كود، اسم، عدد المقاولين) — نفس توزيع الجدول الحقيقي: 21 / 7 / 13
    ("24-01", "منتجع الواحة الزرقاء - الساحل الشمالي", 21),
    ("24-02", "كمبوند حدائق النخيل - القاهرة الجديدة", 7),
    ("24-03", "فندق شاطئ المرجان - الغردقة", 13),
]
N_CONTRACTORS, N_CERTIFICATES = 23, 219
DATE_FROM, DATE_TO = dt.date(2024, 2, 28), dt.date(2026, 9, 16)

ACTIVITIES = {  # كود: (الاسم، الوحدة، صيغة البيان، الفئة من/إلى)
    1: ("خرسانات عادية", "م3", "بالمتر المكعب توريد وصب خرسانة عادية {v} {ls} {e} والسعر يشمل الشدات والمعدات.", (900, 1600)),
    2: ("خرسانات مسلحة", "م3", "بالمتر المكعب توريد وصب خرسانة مسلحة {v} {ls} {e} شاملة حديد التسليح والشدات.", (2500, 4200)),
    3: ("عزل خارجي", "م2", "بالمتر المسطح دهان {v} بيتومين على البارد للعزل الخارجي {ls} {e} مع تجهيز السطح.", (80, 190)),
    4: ("عزل داخلي", "م2", "بالمتر المسطح توريد وتركيب العزل الأسمنتي {ls} {e} من الداخل {v} والسعر يشمل التطهير والتمعيط.", (120, 260)),
    5: ("اعمال محارة", "م2", "بالمتر المسطح أعمال محارة {v} {ls} {e} بمونة الأسمنت والرمل والسعر يشمل البؤج والأوتار.", (90, 170)),
    6: ("تركيب شبكات مواسير", "م.ط", "بالمتر الطولي توريد وتركيب مواسير UPVC {v} {ls} {e} شاملة القطع الخاصة والاختبار.", (60, 240)),
    7: ("اعمال كهرباء", "عدد", "بالعدد توريد وتركيب {v} {ls} {e} شاملة الأسلاك والعلب والتوصيل.", (250, 900)),
    8: ("اعمال رخام", "م2", "بالمتر المسطح توريد وتركيب رخام {v} {ls} {e} شامل اللحامات والتشطيب النهائي.", (700, 1500)),
    9: ("توريد وتركيب زجاج", "م2", "بالمتر المسطح توريد وتركيب زجاج سيكوريت {v} {ls} {e} شامل الإكسسوارات.", (1100, 2400)),
    10: ("دهانات", "م2", "بالمتر المسطح دهان {v} {ls} {e} بعد التجهيز بالمعجون والصنفرة.", (45, 120)),
    11: ("اعمال حفر وردم", "م3", "بالمتر المكعب أعمال {v} {ls} {e} مع النقل للمقالب العمومية.", (60, 140)),
    12: ("تركيب لاينر", "م2", "بالمتر المسطح توريد وتركيب لاينر PVC {v} {ls} {e} شامل اللحامات والاختبار.", (260, 520)),
}
VARIANTS = {
    1: ["بسمك 10 سم", "بسمك 15 سم", "تحت الأرضيات", "للنظافة"], 2: ["للحوائط", "للبلاطات", "للقواعد", "للسملات"],
    3: ["عدد 2 طبقة", "عدد 3 طبقات", "مع طبقة حماية", "مع شبكة فايبر"], 4: ["بعدد 2 طبقة", "بعدد 3 طبقات", "مع وزرة", "مع ترميم التكسير"],
    5: ["تخشين", "بطانة وظهارة", "للأسقف", "للواجهات"], 6: ["قطر 50 مم", "قطر 75 مم", "قطر 110 مم", "قطر 160 مم"],
    7: ["نقطة إنارة", "نقطة بريزة", "كشاف LED", "لوحة توزيع فرعية"], 8: ["جلالة", "تريستا", "صني", "كرارة"],
    9: ["سمك 10 مم", "سمك 12 مم", "مزدوج", "عاكس"], 10: ["3 أوجه بلاستيك", "2 وجه زيت", "إيبوكسي", "مقاوم للرطوبة"],
    11: ["حفر", "ردم بالرمال", "إحلال", "تسوية ودمك"], 12: ["سمك 1.5 مم", "سمك 2 مم", "مقوى", "مضاد للانزلاق"],
}
ELEMENTS = ["بحيرة رقم (1)", "بحيرة رقم (2)", "حمام السباحة الرئيسي", "حمام الأطفال", "خزان الموازنة",
            "غرفة الطلمبات", "المبنى الإداري", "الشلال", "النافورة الرئيسية"]
SCOPES = ["حوائط", "أرضيات", "غرفة المعدات", "الأسقف", "الواجهات", "الممرات", "القاع"]
DEDUCTIONS = [("خصم يوميات عمال والبند يشمل تكلفة اليومية والسهرة", "عدد", 450),
              ("خصم مخالفات السلامة المهنية", "عدد", 500),
              ("خصم استهلاك المياه والكهرباء", "مقطوعية", 1500),
              ("خصم إصلاح أعمال معيبة", "مقطوعية", 3000)]
FIRST = ["أحمد", "محمد", "محمود", "مصطفى", "إبراهيم", "حسن", "خالد", "سامح", "طارق", "عمرو", "كريم", "وليد",
         "ياسر", "هشام", "رامي", "شريف", "عادل", "سعيد", "جمال", "فتحي", "نادر", "أيمن"]
LAST = ["عبد الرحمن", "السيد", "منصور", "الشافعي", "عبد الله", "البدري", "النجار", "الحداد", "سالم", "فؤاد",
        "رضوان", "الفقي", "عثمان", "حمدي", "زكي", "الدسوقي", "المهدي"]
FIRMS = ["النخبة", "الريادة", "الأفق", "البناء الحديث", "الصفوة", "المستقبل", "الإتقان", "الرواد", "الهندسة المتحدة"]
NOTES = ["تم الاستلام", "بعد الاعتماد من الاستشاري", "خصم 10% لحين الاستلام النهائي", "طبقاً للمقايسة المعدلة"]
SIGNERS = ["م. هاني فوزي", "م. منى عادل", "أ. سامي جرجس", "م. رشا كمال", "م. علاء شوقي"]

# أشكال «اللخبطة» — كل واحدة بتتوزّع على ملف (بالدور)
MESS = ["shift", "spelling", "arabic_digits", "text_numbers", "date_text", "date_serial", "date_arabic",
        "blank_sheet", "notes_sheet", "missing_code", "wrong_code", "units_spaces"]
WRONG_CODE = 999999

HEAD_LABELS = {"project": "أسم المشروع :", "contractor": "أسم المقاول :", "nid": "الرقم القومي للمقاول :",
               "activity": "نوع الاعمال :", "value": "قيمه التعاقد :", "advance": "قيمة الدفعه المقدمة :",
               "account": "رقم الحساب :", "date": "تاريخ المستخلص :", "number": "رقم المستخلص :",
               "cdate": "تاريخ توقيع عقد المقاول :", "contract_no": "رقم العقد :", "duration": "مدة التنفيذ :",
               "code": "كود المقاول :"}
SPELLING = {"project": "اسم المشروع:", "contractor": "اسم  المقاول", "value": "قيمة التعاقد :",
            "advance": "قيمة الدفعة المقدمة", "date": "تاريخ المستخلص", "number": "رقم المستخلص:"}
SECTION_TITLES = {1: "الاعمال التعاقدية :-", 2: "الاعمال الاضافية :-", 3: "الخصومات :-"}
SECTION_SPELLING = {1: "الأعمال التعاقدية", 2: "الأعمال الإضافية :", 3: "الخصميات"}
SUBTOTALS = {1: "إجمالى الأعمال التعاقدية", 2: "إجمالى الأعمال الإضافية", 3: "إجمالى الخصومات"}
UNIT_MESS = {"م2": "م٢", "م3": "متر مكعب", "م.ط": "متر طولي", "عدد": " عدد ", "مقطوعية": "مقطوعيه"}

_AR = str.maketrans("0123456789.", "٠١٢٣٤٥٦٧٨٩٫")
_THIN = Side(style="thin", color="B7C3D0")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEAD_FILL = PatternFill("solid", fgColor="DCE6F1")
_SEC_FILL = PatternFill("solid", fgColor="F2F2F2")


def _num_text(v: float) -> str:
    return f"{v:.3f}".rstrip("0").rstrip(".")


# ── التخطيط (من غير ملفات): مين، فين، كام مستخلص، وإيه البنود ──
def _contractors(rng):
    names, seen = [], set()
    while len(names) < N_CONTRACTORS + 15:         # زيادة: الملف الحقيقي فيه مقاولين أكتر من اللي اشتغلوا
        style = rng.random()
        if style < 0.35:
            n = f"{rng.choice(FIRST)} {rng.choice(FIRST)} {rng.choice(LAST)}"
        elif style < 0.6:
            n = f"مؤسسة {rng.choice(LAST)} للمقاولات"
        elif style < 0.85:
            n = f"شركة {rng.choice(FIRMS)} للمقاولات العمومية"
        else:
            n = f"{rng.choice(FIRST)} {rng.choice(LAST)} وشركاه"
        if n not in seen:
            seen.add(n)
            names.append(n)
    out = []
    for i, n in enumerate(names):
        out.append({"code": 200101 + i, "name": n, "activity": rng.choice(list(ACTIVITIES)),
                    "nid": "2" + "".join(str(rng.randint(0, 9)) for _ in range(13)),
                    "vat": rng.random() < 0.8})
    return out


def _split(total: int, parts: int, rng, lo=1, hi=12) -> list[int]:
    counts = [lo] * parts
    for _ in range(max(0, total - lo * parts)):
        candidates = [i for i in range(parts) if counts[i] < hi]
        counts[rng.choice(candidates)] += 1
    return counts


def _plan(rng, scale: float):
    people = _contractors(rng)
    working = people[:N_CONTRACTORS]
    files = []
    for code, pname, n in PROJECTS:
        n = max(1, round(n * scale))
        for c in rng.sample(working, n):
            files.append({"project": (code, pname), "contractor": c})
    rng.shuffle(files)
    certs = _split(max(len(files), round(N_CERTIFICATES * scale)), len(files), rng)
    for f, n in zip(files, certs):
        f["certificates"] = n
    return people, files


def _contract(rng, activity: int, n_items: int):
    name, unit, tpl, (lo, hi) = ACTIVITIES[activity]
    groups = []
    for e in rng.sample(ELEMENTS, rng.randint(2, 4)):
        groups.append((e, rng.choice(SCOPES)))
    items = []
    for i in range(n_items):
        e, s = groups[i % len(groups)]
        ls = "لل" + s[2:] if s.startswith("ال") else "ل" + s           # «للواجهات» / «لحوائط»
        items.append({"element": e, "scope": s, "unit": unit,
                      "description": tpl.format(v=rng.choice(VARIANTS[activity]), ls=ls, e=e),
                      "notes": rng.choice(NOTES) if rng.random() < 0.04 else None,
                      "rate": float(rng.randint(lo, hi)), "qty": float(rng.randint(20, 400)),
                      "progress": rng.choice([0.9, 0.9, 1.0, 0.85])})
    return items


# ── الكتابة ──────────────────────────────────────────────────────────────
class _Sheet:
    """كتابة شيت مستخلص بالشكل الحقيقي، مع «لخبطة» حسب أشكال الملف."""

    def __init__(self, ws, mess: set, rng):
        self.ws, self.mess, self.rng = ws, mess, rng
        self.dr, self.dc = (2, 1) if "shift" in mess else (0, 0)
        ws.sheet_view.rightToLeft = True

    def put(self, r, c, v, *, kind=None, bold=False, fill=None, box=False, fmt=None):
        cell = self.ws.cell(r + self.dr, c + self.dc)
        if isinstance(v, float) and kind == "num" and v is not None:
            if "arabic_digits" in self.mess and self.rng.random() < 0.35:
                v = _num_text(v).translate(_AR)
            elif "text_numbers" in self.mess and self.rng.random() < 0.35:
                v = f"{v:,.3f}".rstrip("0").rstrip(".")      # «1,250.5» — نفس القيمة بالظبط
        cell.value = v
        if bold:
            cell.font = Font(bold=True)
        if fill:
            cell.fill = fill
        if box:
            cell.border = _BOX
        if fmt and not isinstance(v, str):
            cell.number_format = fmt
        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        return cell

    def merge(self, r1, c1, r2, c2):
        self.ws.merge_cells(start_row=r1 + self.dr, start_column=c1 + self.dc,
                            end_row=r2 + self.dr, end_column=c2 + self.dc)

    def date(self, d: dt.date):
        if "date_text" in self.mess:
            return d.strftime("%d/%m/%Y")
        if "date_arabic" in self.mess:
            return d.strftime("%d/%m/%Y").translate(_AR)
        if "date_serial" in self.mess:
            return (dt.datetime(d.year, d.month, d.day) - dt.datetime(1899, 12, 30)).days
        return dt.datetime(d.year, d.month, d.day)

    def label(self, key):
        return SPELLING.get(key, HEAD_LABELS[key]) if "spelling" in self.mess else HEAD_LABELS[key]


def _write_certificate(ws, mess, rng, f, k, cert, rows_truth):
    s = _Sheet(ws, mess, random.Random(f"{f['file']}|{ws.title}"))   # اللخبطة من مولّد منفصل: نفس البيانات بلخبطة ومن غيرها
    c, (pcode, pname) = f["contractor"], f["project"]
    project = f"{pcode} - {pname}"
    name = c["name"]
    if "units_spaces" in mess:
        name = "  " + name.replace(" ", "  ", 1) + " "
    code = {"missing_code": None, "wrong_code": WRONG_CODE}.get(next((m for m in mess if m.endswith("_code")), ""), c["code"])
    for col, w in zip("ABCDEFGHIJKLMNOPQ", (6, 44, 10, 9, 12, 10, 14, 10, 10, 10, 9, 9, 9, 13, 13, 13, 16)):
        ws.column_dimensions[col].width = w

    s.put(2, 1, "شركة", bold=True)
    s.put(2, 3, COMPANY, bold=True)
    head = [(4, "project", project, "account", f["account"]), (5, "contractor", name, "date", s.date(cert["date"])),
            (6, "nid", c["nid"], "number", k), (7, "activity", ACTIVITIES[c["activity"]][0], "cdate", s.date(f["contract_date"])),
            (8, "value", f["contract_value"], "duration", f["duration"]), (9, "advance", f["advance"], "code", code)]
    for r, lk, lv, rk, rv in head:
        s.put(r, 1, s.label(lk), bold=True)
        s.put(r, 3, lv, kind="num" if isinstance(lv, float) else None, fmt="#,##0.00" if isinstance(lv, float) else None)
        s.merge(r, 3, r, 6) if lk != "value" else s.merge(r, 3, r, 4)
        s.put(r, 10, s.label(rk), bold=True)
        s.put(r, 12, rv, fmt="dd/mm/yyyy" if isinstance(rv, dt.datetime) else None)
    s.put(8, 6, s.label("contract_no"), bold=True)
    s.put(8, 8, f["contract_no"])

    heads = {1: "م", 2: "بيان الاعمال", 4: "الوحدة", 5: "الكمية التعاقدية", 6: "الفئة", 7: "اجمال التعاقد",
             8: "الكميات", 11: "نسبه الانجاز %", 14: "الإجمالى", 17: "ملاحظات"}
    for col, text in heads.items():
        s.put(11, col, text, bold=True, fill=_HEAD_FILL, box=True)
    for col in (1, 4, 5, 6, 7, 17):
        s.merge(11, col, 12, col)
    s.merge(11, 2, 12, 3)
    for start in (8, 11, 14):
        s.merge(11, start, 11, start + 2)
        for j, t in enumerate(("سابقة", "حالية", "إجمالية")):
            s.put(12, start + j, t, bold=True, fill=_HEAD_FILL, box=True)

    r, serial = 14, 0
    total_curr = total_all = 0.0
    for sec in (1, 2, 3):
        lines = cert["sections"][sec]
        if not lines:
            continue
        title = SECTION_SPELLING[sec] if "spelling" in mess else SECTION_TITLES[sec]
        s.put(r, 1, title, bold=True, fill=_SEC_FILL)
        s.merge(r, 1, r, 17)
        r += 1
        group = None
        sec_curr = sec_total = 0.0
        for it in lines:
            g = (it["element"], it["scope"])
            if sec != 3 and g != group:
                s.put(r, 1, f"{g[0]} — {g[1]}", bold=True)
                s.merge(r, 1, r, 17)
                group = g
                r += 1
            serial += 1
            unit = UNIT_MESS.get(it["unit"], it["unit"]) if "units_spaces" in mess else it["unit"]
            vals = {1: float(serial), 2: it["description"], 4: unit, 5: it["qty"], 6: it["rate"], 7: it["qty"] * it["rate"],
                    8: it["qp"], 9: it["qc"], 10: it["qt"], 11: it["pp"], 12: it["pc"], 13: it["pt"],
                    14: it["ap"], 15: it["ac"], 16: it["at"], 17: it.get("notes")}
            for col, v in vals.items():
                if v is None:
                    continue
                pct = col in (11, 12, 13)
                s.put(r, col, v, kind=None if col in (1, 11, 12, 13) else "num", box=True,
                      fmt="0%" if pct else ("#,##0.00" if col >= 5 else None))
            s.merge(r, 2, r, 3)
            r += 1
            sec_curr += it["ac"]
            sec_total += it["at"]
            rows_truth.append({"file": f["file"], "sheet": ws.title, "project_code": int(pcode.replace("-", "")),
                               "contractor_code": c["code"] if code is None else code, "number": k,
                               "date": cert["date"], "section": sec, "element": it["element"] if sec != 3 else "full_scope",
                               "scope": it["scope"] if sec != 3 else "full_scope", "description": it["description"],
                               "unit": it["unit"], "rate": it["rate"], "contract_qty": it["qty"],
                               "qty_prev": it["qp"], "qty_curr": it["qc"], "qty_total": it["qt"],
                               "progress_prev": it["pp"], "progress_curr": it["pc"], "progress_total": it["pt"],
                               "amount_prev": it["ap"], "amount_curr": it["ac"], "amount_total": it["at"],
                               "vat": c["vat"]})
        s.put(r, 1, SUBTOTALS[sec], bold=True)
        s.merge(r, 1, r, 13)
        s.put(r, 15, round(sec_curr, 2), fmt="#,##0.00", bold=True)
        s.put(r, 16, round(sec_total, 2), fmt="#,##0.00", bold=True)
        sign = -1 if sec == 3 else 1
        total_curr += sign * sec_curr
        total_all += sign * sec_total
        r += 2

    s.put(r, 1, "إجمالى أعمال المستخلص", bold=True, fill=_HEAD_FILL)
    s.merge(r, 1, r, 13)
    s.put(r, 15, round(total_curr, 2), fmt="#,##0.00", bold=True)
    s.put(r, 16, round(total_all, 2), fmt="#,##0.00", bold=True)
    wht = round(total_curr * 0.01, 2)
    ins = round(total_curr * 0.05, 2)
    footer = [("نسبة ضريبة الخصم :", "1%"), ("ضرائب", wht), ("تأمينات اجتماعية", ins),
              ("ملاحظات الضرائب :", "خاضع لضريبة القيمة المضافة" if c["vat"] else "لا يوجد ضريبة"),
              ("صافى المستخلص", round(total_curr - wht - ins, 2))]
    for i, (lab, v) in enumerate(footer, 1):
        s.put(r + i, 10, lab, bold=True)
        s.put(r + i, 12, v, fmt="#,##0.00" if isinstance(v, float) else None)
    r += len(footer) + 3
    for col, (role, who) in zip((2, 5, 8, 11), zip(("مهندس الموقع", "مدير الموقع", "مراقب التكاليف", "مدير المشروعات"),
                                                     rng.sample(SIGNERS, 4))):
        s.put(r, col, role, bold=True)
        s.put(r + 1, col, who)


def _certificates(rng, f):
    """قيم كل مستخلص: الكميات والنسب والمبالغ تراكمية (السابق = إجمالي المستخلص اللي قبله)."""
    act = f["contractor"]["activity"]
    contract = _contract(rng, act, rng.randint(13, 24))     # النسب زي الجدول الحقيقي: 76% تعاقدية، 19% إضافية، 5% خصومات
    extra_start = rng.randint(1, max(1, (f["certificates"] + 1) // 2))
    extras = _contract(rng, act, rng.randint(4, 10)) if rng.random() < 0.85 else []
    for it in extras:
        it["description"] = "أعمال إضافية: " + it["description"]
    deductions = [dict(zip(("description", "unit", "rate"), d), element=None, scope=None, qty=float(rng.randint(5, 40)),
                       progress=1.0, notes=None) for d in rng.sample(DEDUCTIONS, rng.randint(1, 3))]
    state = {id(it): (0.0, 0.0, 0.0) for it in contract + extras + deductions}     # (كمية، نسبة، مبلغ) لحد دلوقتي
    start = dt.date.fromordinal(rng.randint(DATE_FROM.toordinal(), dt.date(2025, 9, 1).toordinal()))
    f["contract_date"] = start - dt.timedelta(days=rng.randint(5, 25))
    f["contract_value"] = float(round(sum(it["qty"] * it["rate"] for it in contract) * rng.uniform(1.0, 1.15), -2))
    f["advance"] = float(round(f["contract_value"] * rng.choice([0, 0, 0.1, 0.15]), -2))
    f["duration"] = float(rng.choice([3, 4, 6, 8, 12]))
    f["contract_no"] = str(rng.randint(100, 480))
    f["account"] = rng.randint(1000, 9999)
    n = f["certificates"]
    step = max(10, min(60, (DATE_TO - start).days // max(1, n)))
    certs = []
    for k in range(1, n + 1):
        date = start + dt.timedelta(days=step * (k - 1) + rng.randint(0, 5))
        date = min(date, DATE_TO)
        sections = {1: [], 2: [], 3: []}
        lines = [(1, it) for it in contract] + ([(2, it) for it in extras] if k >= extra_start else []) \
            + [(3, it) for it in deductions if rng.random() < 0.6]
        for sec, it in lines:
            q0, p0, a0 = state[id(it)]
            done = min(1.0, k / n * rng.uniform(0.9, 1.05)) if sec != 3 else None
            qt = round(it["qty"] * done, 3) if sec != 3 else round(q0 + rng.randint(1, 6), 3)
            qt = max(qt, q0)
            pt = it["progress"]
            at = round(qt * it["rate"] * pt, 3)
            state[id(it)] = (qt, pt, at)
            sections[sec].append({**it, "qp": q0, "qc": round(qt - q0, 3), "qt": qt, "pp": p0, "pc": pt, "pt": pt,
                                  "ap": a0, "ac": round(at - a0, 3), "at": at})
        certs.append({"date": date, "sections": sections})
    return certs


def generate(out_dir, seed: int = 7, scale: float = 1.0, messy: bool = True) -> pd.DataFrame:
    """بيكتب الملفات ويرجّع «الحقيقة» (القيم الصح لكل بند)."""
    rng = random.Random(seed)
    out = Path(out_dir)
    root = out / "المستخلصات"
    root.mkdir(parents=True, exist_ok=True)
    people, files = _plan(rng, scale)
    truth = []
    for i, f in enumerate(files):
        mess = {MESS[j] for j in range(len(MESS)) if messy and j % len(files) == i}
        c, (pcode, pname) = f["contractor"], f["project"]
        folder = root / f"{pcode} - {pname}"
        folder.mkdir(exist_ok=True)
        fname = f"مستخلص مقاول - ({c['name']}) - ({ACTIVITIES[c['activity']][0]}) -({pname.split(' - ')[0]}).xlsx"
        f["file"] = f"{folder.name}/{fname}"
        wb = Workbook()
        wb.remove(wb.active)
        for k, cert in enumerate(_certificates(rng, f), 1):
            _write_certificate(wb.create_sheet(f"Invoice.{k:02d}"), mess, rng, f, k, cert, truth)
        if "blank_sheet" in mess:
            wb.create_sheet("Sheet1")
        if "notes_sheet" in mess:
            ws = wb.create_sheet("ملاحظات")
            ws["A1"], ws["A2"] = "ملاحظات المراجعة", "يراجع ما سبق صرفه مع الإدارة المالية قبل الصرف."
        wb.save(folder / fname)
    _write_reference(out / "المقاولين.xlsx", people)
    return pd.DataFrame(truth)


def _write_reference(path: Path, people):
    wb = Workbook()
    ws = wb.active
    ws.title = "المقاولين"
    ws.sheet_view.rightToLeft = True
    ws.append(["كود المقاول", "اسم المقاول", "تخصص المقاولين"])
    for p in sorted(people, key=lambda p: p["code"]):
        ws.append([p["code"], p["name"], ACTIVITIES[p["activity"]][0]])
    ws2 = wb.create_sheet("النشاط")
    ws2.sheet_view.rightToLeft = True
    ws2.append(["id", "النشاط"])
    for code, (name, *_rest) in ACTIVITIES.items():
        ws2.append([code, name])
    for w in (ws, ws2):
        w.column_dimensions["A"].width, w.column_dimensions["B"].width, w.column_dimensions["C"].width = 14, 40, 24
        for cell in w[1]:
            cell.font = Font(bold=True)
    wb.save(path)


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    p = argparse.ArgumentParser(description="مولّد مستخلصات وهمية")
    p.add_argument("out", nargs="?", default="sample_data")
    p.add_argument("--scale", type=float, default=1.0)
    p.add_argument("--seed", type=int, default=7)
    p.add_argument("--clean", action="store_true", help="من غير لخبطة مقصودة")
    a = p.parse_args(argv)
    truth = generate(a.out, seed=a.seed, scale=a.scale, messy=not a.clean)
    print(f"✓ {truth['file'].nunique()} ملف، {truth.groupby(['file', 'sheet']).ngroups} مستخلص، "
          f"{len(truth):,} بند → {a.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
