"""الصفحة 1 — الأداة: المصدر ← «اجمع» ← الناتج (قبل وبعد) ← تحميل."""
import shutil
from collections import Counter
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

from app_pages.common import (SAMPLE_CONTRACTORS, SAMPLE_FOLDER, count, excel_bytes, hero, issues_bytes,
                              page_setup, rtl, run_merge, unpack_upload)

page_setup()
hero("دمج فواتير Excel",
     "يقرأ كل ملفات وشيتات المستخلصات في فولدر — فولدر لكل مشروع، ملف لكل مقاول، شيت لكل مستخلص — "
     "ويستخرج البيانات الرئيسية والبنود، وينظّف الأرقام والتواريخ، ويخرج جدولاً واحداً جاهزاً للتحليل.")


@st.cache_data(show_spinner=False)
def folder_tree(folder: str):
    """{مشروع: [(ملف، عدد الشيتات)]} — من غير ما نقرا البيانات نفسها."""
    tree = {}
    for path in sorted(Path(folder).rglob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        wb = openpyxl.load_workbook(path, read_only=True)
        tree.setdefault(path.parent.name, []).append((path.name, len(wb.sheetnames)))
        wb.close()
    return tree


@st.cache_data(show_spinner=False)
def raw_sheet(path: str, sheet: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = [list(r)[:17] for r in wb[sheet].iter_rows(values_only=True)]
    wb.close()
    cols = [openpyxl.utils.get_column_letter(i + 1) for i in range(17)]
    df = pd.DataFrame(rows, columns=cols, dtype=object)
    df = df.map(lambda v: "" if v is None or (isinstance(v, float) and v != v)
                else (v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v)))
    return df


# ── 1) المصدر ──
st.markdown('<span class="step">1</span> **الملفات اللي هتتجمع**', unsafe_allow_html=True)
source = st.segmented_control("المصدر", ["البيانات التجريبية", "ارفع ملفاتك"], default="البيانات التجريبية",
                              label_visibility="collapsed")
folder = contractors = tmp = None
if source == "ارفع ملفاتك":
    st.markdown('<div class="note">ارفع ملف <b>zip</b> فيه فولدرات المشاريع (جوّه كل فولدر ملفات المقاولين)، '
                'ومعاه ملف المقاولين لو عايز الربط بالكود. الملفات بتتعالج في الذاكرة وبتتمسح بعد الدمج.</div>',
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    up_zip = c1.file_uploader("فولدرات المستخلصات (zip)", type=["zip"])
    up_ref = c2.file_uploader("ملف المقاولين (اختياري)", type=["xlsx"])
else:
    tree = folder_tree(str(SAMPLE_FOLDER))
    files = sum(len(v) for v in tree.values())
    sheets = sum(n for v in tree.values() for _, n in v)
    st.markdown(f'<div class="note">بيانات <b>وهمية</b> بنفس شكل وحجم مستخلصات حقيقية: '
                f'<b>{len(tree)}</b> فولدر مشاريع، <b>{files}</b> ملف مقاول، <b>{sheets}</b> شيت. '
                'كام ملف فيهم «لخبطة» مقصودة (صفوف متزقّة، إملاء مختلف، أرقام عربي، تواريخ مكتوبة كنص، '
                'شيت فاضي، كود مقاول ناقص) — عشان تشوف الأداة بتنضّفها.</div>', unsafe_allow_html=True)
    with st.expander("شوف الفولدرات والملفات"):
        for project, items in tree.items():
            st.markdown(f"📁 **{project}** — {len(items)} ملف")
            st.caption("  ·  ".join(f"{name.replace('.xlsx', '')} ({n} شيت)" for name, n in items))

# ── 2) الدمج ──
st.markdown('<span class="step">2</span> **الدمج**', unsafe_allow_html=True)
if st.button("اجمع الملفات في جدول واحد", type="primary", width="stretch"):
    try:
        if source == "ارفع ملفاتك":
            if not up_zip:
                st.warning("ارفع ملف الـ zip الأول.")
                st.stop()
            folder, contractors, tmp = unpack_upload(up_zip, up_ref)
            label = up_zip.name
        else:
            folder, contractors, label = SAMPLE_FOLDER, SAMPLE_CONTRACTORS, "البيانات التجريبية"
        res, secs = run_merge(folder, contractors, label)
        st.session_state["raw_root"] = str(folder) if tmp is None else None
    except Exception as e:      # noqa: BLE001
        st.error(f"الدمج مكملش: {e}")
        st.stop()
    finally:
        if tmp is not None:
            shutil.rmtree(tmp, ignore_errors=True)

if "result" not in st.session_state:
    st.info("دوس «اجمع» عشان تشوف الأداة شغّالة.")
    st.stop()

items, issues, stats, label = st.session_state["result"]
kinds = Counter(issues["النوع"])

# ── 3) النتيجة ──
st.markdown(f'<span class="step">3</span> **النتيجة** — {label}', unsafe_allow_html=True)
k = st.columns(6)
k[0].metric("ملفات", count(stats.get("files", 0)))
k[1].metric("مستخلصات", count(stats.get("sheets", 0)))
k[2].metric("بنود", count(stats.get("items", 0)))
k[3].metric("مقاولين", count(stats.get("contractors", 0)))
k[4].metric("اتصلّح / اتخطّى", f"{kinds.get('اتصلّح', 0)} / {kinds.get('اتخطّى', 0)}")
k[5].metric("الوقت", f"{stats.get('seconds', 0)} ث")

if st.session_state.get("raw_root") and len(items):
    with st.expander("قبل وبعد: شيت مستخلص واحد ← سطوره في الجدول", expanded=True):
        places = items["مكان الملف"].str.extract(r"^(.*) › (.*) \(صف \d+\)$").drop_duplicates()
        options = [f"{f} › {s}" for f, s in zip(places[0], places[1])]
        pick = st.selectbox("اختار مستخلص", options, index=min(5, len(options) - 1),
                            format_func=lambda o: o.split("/")[-1])
        f, s = pick.split(" › ")
        left, right = st.columns([1.15, 1])
        left.caption("الشيت زي ما هو في الملف")
        left.dataframe(raw_sheet(str(Path(st.session_state["raw_root"]) / f), s), height=420, hide_index=True)
        rows = items[items["مكان الملف"].str.startswith(pick + " (")]
        right.caption(f"اتحوّل لـ {len(rows)} سطر بنفس أعمدة الجدول")
        right.dataframe(rtl(rows[["القسم", "اسم العنصر", "بيان الاعمال", "الوحدة", "الكميات - إجمالية",
                                  "نسبة الانجاز - إجمالية", "الإجمالي - حالية"]]), height=420, hide_index=True)

st.markdown("**الجدول كامل** — نفس الـ 41 عمود، وعمود «مكان الملف» بيقول كل سطر جاي منين")
st.dataframe(items, height=440, hide_index=True,
             column_config={"تاريخ المستخلص": st.column_config.DateColumn(format="DD/MM/YYYY"),
                            "تاريخ توقيع العقد": st.column_config.DateColumn(format="DD/MM/YYYY")})
d1, d2 = st.columns(2)
d1.download_button("⬇ تحميل الجدول (Excel)", excel_bytes(items), "جدول مقاولات الباطن.xlsx", width="stretch",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
d2.download_button("⬇ تحميل تقرير المشاكل", issues_bytes(issues), "تقرير المشاكل.xlsx", width="stretch",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
