"""الصفحة 1 — الأداة: شكل الملفات (ملف الإعدادات) ← المصدر ← «اجمع» ← الناتج (قبل وبعد) ← تحميل."""
import shutil
from collections import Counter
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

from app_pages.common import (count, excel_bytes, fixed_values, hero, issues_bytes, page_setup, profiles, rtl,
                              run_merge, sample_paths, unpack_upload)
from app_pages.model_ui import model_flow
from invoice_merger.profile import ProfileError, load

page_setup()
hero("دمج فواتير Excel",
     "يقرأ كل ملفات وشيتات Excel في فولدر — فولدر لكل مشروع أو فرع، ملف لكل مقاول أو عميل، شيت لكل مستخلص أو فاتورة — "
     "ويستخرج البيانات الرئيسية والبنود، وينظّف الأرقام والتواريخ، ويخرج جدولاً واحداً جاهزاً للتحليل. "
     "ولو ملفاتك بشكل تاني، اختار «من ملف نموذج» وعلّم على شيت واحد منها، والأداة تتعلّم الشكل.")

MODEL = "من ملف نموذج (علّم على شيت من ملفاتك)"


@st.cache_data(show_spinner=False)
def folder_tree(folder: str):
    """{فولدر: [(ملف، عدد الشيتات)]} — من غير ما نقرا البيانات نفسها."""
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
    rows = [(list(r) + [None] * 17)[:17] for r in wb[sheet].iter_rows(values_only=True)]   # الشيتات الضيقة بتتكمّل
    wb.close()
    cols = [openpyxl.utils.get_column_letter(i + 1) for i in range(17)]
    df = pd.DataFrame(rows, columns=cols, dtype=object)
    return df.map(lambda v: "" if v is None or (isinstance(v, float) and v != v)
                  else (v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v)))


# ── 1) شكل الملفات ──
st.markdown('<span class="step">1</span> **شكل الملفات**', unsafe_allow_html=True)
built_in = profiles()
choice = st.selectbox("شكل الملفات", list(built_in) + [MODEL], label_visibility="collapsed")
if choice == MODEL:
    st.markdown('<div class="note">ارفع ملفاتك، واختار منها شيت واحد يبقى <b>النموذج</b>. الأداة هتطلّع منه '
                'الخانات والجدول والإجماليات، وانت تعلّم على اللي محتاجه — والباقي بيتقري بنفس الشكل.</div>',
                unsafe_allow_html=True)
    spec, up_zip, up_ref = model_flow(2)
    profile = load(spec)
    source, merge_step = "ارفع ملفاتك", 4
else:
    spec = built_in[choice]
    try:
        profile = load(spec)
    except ProfileError as e:
        st.error(f"ملف الإعدادات: {e}")
        st.stop()
    st.markdown(f'<div class="note"><b>{profile.name}</b> — {profile.description}</div>', unsafe_allow_html=True)
    with st.expander("ملف الإعدادات (الكلمات اللي الأداة بتدوّر عليها)"):
        text = Path(spec).read_text(encoding="utf-8")
        st.code(text, language="toml")
        st.download_button("⬇ تحميل ملف الإعدادات", text.encode("utf-8"), f"{Path(spec).stem}.toml", mime="text/plain")

    # ── 2) المصدر ──
    st.markdown('<span class="step">2</span> **الملفات اللي هتتجمع**', unsafe_allow_html=True)
    sample_folder, sample_ref = sample_paths(profile)
    sources = (["البيانات التجريبية"] if sample_folder else []) + ["ارفع ملفاتك"]
    source = st.segmented_control("المصدر", sources, default=sources[0], label_visibility="collapsed")
    merge_step = 3
if choice != MODEL and source == "ارفع ملفاتك":
    st.markdown('<div class="note">ارفع ملف <b>zip</b> فيه الفولدرات (جوّه كل فولدر ملفات Excel)، ومعاه الملف '
                'المرجعي لو عايز الربط بالكود. الملفات بتتعالج في الذاكرة وبتتمسح بعد الدمج.</div>',
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    up_zip = c1.file_uploader("الفولدرات (zip)", type=["zip"])
    up_ref = c2.file_uploader("الملف المرجعي (اختياري)", type=["xlsx"])
elif choice != MODEL:
    tree = folder_tree(str(sample_folder))
    files = sum(len(v) for v in tree.values())
    sheets = sum(n for v in tree.values() for _, n in v)
    st.markdown(f'<div class="note">بيانات <b>وهمية</b>: <b>{len(tree)}</b> فولدر، <b>{files}</b> ملف، '
                f'<b>{sheets}</b> شيت. كام ملف فيهم «لخبطة» مقصودة (صفوف متزقّة، إملاء مختلف، أرقام عربي، '
                'تواريخ مكتوبة كنص، شيت فاضي، كود ناقص) — عشان تشوف الأداة بتنضّفها.</div>', unsafe_allow_html=True)
    with st.expander("شوف الفولدرات والملفات"):
        for folder, items in tree.items():
            st.markdown(f"📁 **{folder}** — {len(items)} ملف")
            st.caption("  ·  ".join(f"{name.replace('.xlsx', '')} ({n} شيت)" for name, n in items))

# ── الدمج ──
st.markdown(f'<span class="step">{merge_step}</span> **الدمج**', unsafe_allow_html=True)
if st.button("اجمع الملفات في جدول واحد", type="primary", width="stretch"):
    tmp = None
    try:
        if source == "ارفع ملفاتك":
            if not up_zip:
                st.warning("ارفع ملف الـ zip الأول.")
                st.stop()
            folder, reference, tmp = unpack_upload(up_zip, up_ref)
            label = f"{up_zip.name} — {profile.name}"
        else:
            folder, reference, label = sample_folder, sample_ref, f"البيانات التجريبية — {profile.name}"
        run_merge(folder, reference, label, spec)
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

# ── 4) النتيجة ──
st.markdown(f'<span class="step">{merge_step + 1}</span> **النتيجة** — {label}', unsafe_allow_html=True)
k = st.columns(6)
k[0].metric("فولدرات", count(stats.get("projects", 0)))
k[1].metric("ملفات", count(stats.get("files", 0)))
k[2].metric("شيتات", count(stats.get("sheets", 0)))
k[3].metric("سطور", count(stats.get("items", 0)))
k[4].metric("قيم اتصلّحت / شيتات اتخطّت", f"{count(fixed_values(issues))} / {count(kinds.get('اتخطّى', 0))}",
            help="نفس أرقام صفحة «جودة البيانات»: عدد القيم اللي اتصلّحت، وعدد الشيتات اللي اتخطّت.")
k[5].metric("الوقت", f"{stats.get('seconds', 0)} ث")

if st.session_state.get("raw_root") and len(items):
    with st.expander("قبل وبعد: شيت واحد ← سطوره في الجدول", expanded=True):
        places = items["مكان الملف"].str.extract(r"^(.*) › (.*) \(صف \d+\)$").drop_duplicates()
        options = [f"{f} › {s}" for f, s in zip(places[0], places[1])]
        pick = st.selectbox("اختار شيت", options, index=min(5, len(options) - 1),
                            format_func=lambda o: o.split("/")[-1])
        f, s = pick.split(" › ")
        left, right = st.columns([1.15, 1])
        left.caption("الشيت زي ما هو في الملف")
        left.dataframe(raw_sheet(str(Path(st.session_state["raw_root"]) / f), s), height=420, hide_index=True)
        rows = items[items["مكان الملف"].str.startswith(pick + " (")]
        right.caption(f"اتحوّل لـ {len(rows)} سطر بنفس أعمدة الجدول")
        show = [c for c in ["القسم", "اسم العنصر", "بيان الاعمال", "الوحدة", "الكميات - إجمالية",
                            "نسبة الانجاز - إجمالية", "الإجمالي - حالية"] if c in rows.columns]
        if not show:
            show = [c for c in rows.columns if c not in ("id", "مكان الملف")][-7:]
        right.dataframe(rtl(rows[show]), height=420, hide_index=True)

st.markdown(f"**الجدول كامل** — {len(items.columns)} عمود، وعمود «مكان الملف» بيقول كل سطر جاي منين")
date_cols = {c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in items.columns if str(c).startswith("تاريخ")}
st.dataframe(items, height=440, hide_index=True, column_config=date_cols)
d1, d2 = st.columns(2)
d1.download_button("⬇ تحميل الجدول (Excel)", excel_bytes(items), "الجدول المجمّع.xlsx", width="stretch",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
d2.download_button("⬇ تحميل تقرير المشاكل", issues_bytes(issues), "تقرير المشاكل.xlsx", width="stretch",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
