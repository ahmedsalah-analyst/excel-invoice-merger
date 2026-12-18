"""مولّد فواتير مبيعات وهمية — شكل تاني خالص غير المستخلصات، عشان نثبت إن الأداة بتشتغل
على أي شكل بملف إعدادات (profiles/فواتير_مبيعات.toml).

    python tools/make_invoices_sample.py [الفولدر] [--scale 1.0] [--seed 3] [--clean]

بيعمل:
  <الفولدر>/فواتير_مبيعات/<فرع …>/فواتير - <العميل>.xlsx   (كل شيت = فاتورة)
  <الفولدر>/العملاء.xlsx  — شيت «العملاء» (كود العميل، اسم العميل)

كل الأسماء والأرقام وهمية. ومن غير --clean، كام ملف فيهم «لخبطة» مقصودة زي المستخلصات.
generate() بترجّع «الحقيقة» (DataFrame بالقيم الصح لكل سطر) للاختبارات.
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

COMPANY = "شركة المثال للتوريدات"
BRANCHES = ["فرع القاهرة", "فرع الإسكندرية", "فرع المنصورة", "فرع أسيوط"]
SHOPS = ["سوبر ماركت", "مكتبة", "صيدلية", "محل أدوات منزلية", "معرض", "مخازن", "مؤسسة", "بقالة"]
NAMES = ["النور", "الأمل", "السلام", "الهدى", "الفتح", "الرحمة", "البركة", "الصفا", "المروة", "الإيمان",
         "الحرمين", "النصر", "الوفاء", "الشروق", "الزهراء", "الرضا"]
PRODUCTS = [  # (كود، اسم، وحدة، سعر)
    ("P-101", "زيت عباد الشمس 1 لتر", "كرتونة", 620.0), ("P-102", "سكر أبيض 1 كجم", "شوال", 1450.0),
    ("P-103", "أرز مصري 5 كجم", "شيكارة", 210.0), ("P-104", "مكرونة 400 جم", "كرتونة", 330.0),
    ("P-105", "شاي 250 جم", "علبة", 95.0), ("P-106", "صابون سائل 1 لتر", "كرتونة", 410.0),
    ("P-107", "مناديل ورقية", "باكو", 180.0), ("P-108", "مياه معدنية 1.5 لتر", "شرينك", 75.0),
    ("P-109", "عصير 1 لتر", "كرتونة", 260.0), ("P-110", "جبنة بيضاء 1 كجم", "كرتونة", 840.0),
    ("P-111", "تونة 185 جم", "كرتونة", 1150.0), ("P-112", "منظف أرضيات 3 لتر", "جركن", 140.0),
    ("P-113", "بسكويت", "كرتونة", 290.0), ("P-114", "قهوة 200 جم", "علبة", 165.0),
    ("P-115", "مسحوق غسيل 3 كجم", "شيكارة", 230.0), ("P-116", "عدس 1 كجم", "شوال", 980.0),
]
PAYMENT = ["نقدي", "آجل 30 يوم", "آجل 60 يوم", "تحويل بنكي"]
SALES = ["أ. محمود", "أ. سارة", "أ. كريم", "أ. هبة", "أ. وليد"]
MESS = ["shift", "spelling", "arabic_digits", "text_numbers", "date_text", "blank_sheet", "other_sheet",
        "missing_code", "wrong_code"]
WRONG_CODE = 99999
LABELS = {"no": "رقم الفاتورة :", "date": "تاريخ الفاتورة :", "customer": "اسم العميل :", "code": "كود العميل :",
          "payment": "طريقة الدفع :", "salesman": "المندوب :"}
SPELLING = {"no": "رقم الفاتوره", "customer": "العميل :", "date": "التاريخ:", "payment": "طريقه الدفع"}
FOOT = ("الإجمالي قبل الضريبة", "ضريبة القيمة المضافة 14%", "الإجمالي بعد الضريبة")
FOOT_SPELLING = ("الاجمالى قبل الضريبه", "ضريبه القيمه المضافه", "الاجمالى بعد الضريبه")
HEAD = ("م", "كود الصنف", "الصنف", "الوحدة", "الكمية", "سعر الوحدة", "الخصم", "القيمة")
HEAD_SPELLING = ("م", "كود الصنف", "اسم الصنف", "الوحده", "الكميه", "السعر", "نسبة الخصم", "القيمه")
_AR = str.maketrans("0123456789.", "٠١٢٣٤٥٦٧٨٩٫")
_THIN = Side(style="thin", color="C7D0DB")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_FILL = PatternFill("solid", fgColor="E8F1EC")


def _customers(rng, n=30):
    seen, out = set(), []
    while len(out) < n:
        name = f"{rng.choice(SHOPS)} {rng.choice(NAMES)}"
        if name in seen:
            continue
        seen.add(name)
        out.append({"code": 5001 + len(out), "name": name})
    return out


def _num(v: float) -> str:
    return f"{v:.3f}".rstrip("0").rstrip(".")


def _write_invoice(ws, mess, rng, inv, customer, truth, file_rel):
    mrng = random.Random(f"{file_rel}|{ws.title}")          # اللخبطة من مولّد منفصل
    dr, dc = (3, 2) if "shift" in mess else (0, 0)
    ws.sheet_view.rightToLeft = True

    def put(r, c, v, bold=False, fill=None, box=False, num=False, fmt=None):
        if num and isinstance(v, float):
            if "arabic_digits" in mess and mrng.random() < 0.4:
                v = _num(v).translate(_AR)
            elif "text_numbers" in mess and mrng.random() < 0.4:
                v = f"{v:,.3f}".rstrip("0").rstrip(".")
        cell = ws.cell(r + dr, c + dc, v)
        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        if bold:
            cell.font = Font(bold=True)
        if fill:
            cell.fill = fill
        if box:
            cell.border = _BOX
        if fmt and not isinstance(v, str):
            cell.number_format = fmt

    for col, w in zip("ABCDEFGHIJK", (6, 12, 30, 10, 10, 12, 9, 14, 4, 4, 4)):
        ws.column_dimensions[col].width = w
    label = (lambda k: SPELLING.get(k, LABELS[k])) if "spelling" in mess else (lambda k: LABELS[k])
    put(1, 1, COMPANY, bold=True)
    put(1, 6, "فاتورة مبيعات", bold=True)
    d = inv["date"]
    date_val = d.strftime("%d/%m/%Y") if "date_text" in mess else dt.datetime(d.year, d.month, d.day)
    code = {"missing_code": None, "wrong_code": WRONG_CODE}.get(next((m for m in mess if m.endswith("_code")), ""),
                                                                 customer["code"])
    for r, (lk, lv, rk, rv) in enumerate([("no", inv["no"], "date", date_val),
                                          ("customer", customer["name"], "code", code),
                                          ("payment", inv["payment"], "salesman", inv["salesman"])], start=3):
        put(r, 1, label(lk), bold=True)
        put(r, 3, lv)
        put(r, 5, label(rk), bold=True)
        put(r, 7, rv, fmt="dd/mm/yyyy" if isinstance(rv, dt.datetime) else None)
    heads = HEAD_SPELLING if "spelling" in mess else HEAD
    for c, h in enumerate(heads, 1):
        put(7, c, h, bold=True, fill=_FILL, box=True)
    r = 8
    subtotal = 0.0
    for i, line in enumerate(inv["lines"], 1):
        vals = [float(i), line["code"], line["item"], line["unit"], line["qty"], line["price"], line["discount"],
                line["total"]]
        for c, v in enumerate(vals, 1):
            put(r, c, v, box=True, num=c in (5, 6, 8), fmt="0%" if c == 7 else ("#,##0.00" if c in (6, 8) else None))
        subtotal += line["total"]
        truth.append({"file": file_rel, "sheet": ws.title, "branch": inv["branch"], "invoice_no": inv["no"],
                      "date": d, "customer_code": customer["code"] if code is None else code,
                      "customer": customer["name"], **{k: line[k] for k in ("code", "item", "unit", "qty", "price",
                                                                            "discount", "total")},
                      "subtotal": round(inv["subtotal"], 2), "vat": round(inv["vat"], 2),
                      "grand": round(inv["grand"], 2)})
        r += 1
    r += 1
    foot = FOOT_SPELLING if "spelling" in mess else FOOT
    for lab, v in zip(foot, (inv["subtotal"], inv["vat"], inv["grand"])):
        put(r, 6, lab, bold=True)
        put(r, 8, round(v, 2), bold=True, num=True, fmt="#,##0.00")
        r += 1
    put(r + 1, 1, "البضاعة المباعة لا ترد ولا تستبدل بعد 14 يوم.")


def generate(out_dir, seed: int = 3, scale: float = 1.0, messy: bool = True) -> pd.DataFrame:
    rng = random.Random(seed)
    out = Path(out_dir)
    root = out / "فواتير_مبيعات"
    root.mkdir(parents=True, exist_ok=True)
    customers = _customers(rng)
    files = []
    for branch in BRANCHES:
        for c in rng.sample(customers, max(1, round(8 * scale))):
            files.append((branch, c))
    truth, number = [], 1000
    for i, (branch, c) in enumerate(files):
        mess = {MESS[j] for j in range(len(MESS)) if messy and j % len(files) == i}
        folder = root / branch
        folder.mkdir(exist_ok=True)
        fname = f"فواتير - {c['name']}.xlsx"
        rel = f"{branch}/{fname}"
        wb = Workbook()
        wb.remove(wb.active)
        for _ in range(rng.randint(2, 8)):
            number += rng.randint(1, 9)
            lines = []
            for code, item, unit, price in rng.sample(PRODUCTS, rng.randint(3, 12)):
                qty = float(rng.randint(1, 40))
                disc = rng.choice([0.0, 0.0, 0.05, 0.1])
                lines.append({"code": code, "item": item, "unit": unit, "qty": qty, "price": price, "discount": disc,
                              "total": round(qty * price * (1 - disc), 2)})
            subtotal = sum(l["total"] for l in lines)
            inv = {"no": number, "branch": branch, "lines": lines, "payment": rng.choice(PAYMENT),
                   "salesman": rng.choice(SALES), "subtotal": subtotal, "vat": subtotal * 0.14,
                   "grand": subtotal * 1.14,
                   "date": dt.date(2025, 1, 1) + dt.timedelta(days=rng.randint(0, 364))}
            _write_invoice(wb.create_sheet(f"INV-{number}"), mess, rng, inv, c, truth, rel)
        if "blank_sheet" in mess:
            wb.create_sheet("Sheet1")
        if "other_sheet" in mess:
            ws = wb.create_sheet("ملخص")
            ws["A1"], ws["B1"] = "ملخص حساب العميل", "راجع المديونية مع الحسابات"
        wb.save(folder / fname)
    wb = Workbook()
    ws = wb.active
    ws.title = "العملاء"
    ws.sheet_view.rightToLeft = True
    ws.append(["كود العميل", "اسم العميل"])
    for c in customers:
        ws.append([c["code"], c["name"]])
    ws.column_dimensions["B"].width = 30
    wb.save(out / "العملاء.xlsx")
    return pd.DataFrame(truth)


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    p = argparse.ArgumentParser(description="مولّد فواتير مبيعات وهمية")
    p.add_argument("out", nargs="?", default="sample_data")
    p.add_argument("--scale", type=float, default=1.0)
    p.add_argument("--seed", type=int, default=3)
    p.add_argument("--clean", action="store_true")
    a = p.parse_args(argv)
    t = generate(a.out, seed=a.seed, scale=a.scale, messy=not a.clean)
    print(f"✓ {t['file'].nunique()} ملف، {t.groupby(['file', 'sheet']).ngroups} فاتورة، {len(t):,} سطر → {a.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
