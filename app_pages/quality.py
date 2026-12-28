"""الصفحة 3 — جودة البيانات: كل اللي الأداة اتخطّته أو صلّحته أو محتاج مراجعة، ومكانه بالظبط."""
import re
from collections import Counter

import pandas as pd
import streamlit as st

from app_pages.common import (DEFAULT_SPEC, count, current, fixed_values, hero, page_setup, profile_of, ranked_bars,
                              rtl)
from invoice_merger.profile import load

page_setup()
items, issues, stats, label = current()
profile = profile_of(stats)
is_certificates = profile.name == load(DEFAULT_SPEC).name
hero("جودة البيانات", "الأداة مش بتسكت على المشاكل: كل شيت اتخطّى، وكل قيمة اتصلّحت، وكل حاجة محتاجة "
     "مراجعة متسجّلة هنا بمكانها (الفولدر › الملف › الشيت).", tags=("DATA QUALITY", "RAPIDFUZZ"))
st.caption(f"شكل الملفات: **{profile.name}** — {label}")

kinds = Counter(issues["النوع"])
fixes = issues[issues["النوع"] == "اتصلّح"]["التفاصيل"]
k = st.columns(4)
k[0].metric("شيتات اتقرت", count(stats.get("sheets", 0)))
k[1].metric("شيتات اتخطّت", count(kinds.get("اتخطّى", 0)),
            help=f"شيت فاضي، أو شيت مش من شكل «{profile.name}» (زي شيت ملاحظات أو ملخص)")
k[2].metric("قيم اتصلّحت", count(fixed_values(issues)),
            help="عدد القيم نفسها (مش الشيتات): أرقام عربي، أرقام وتواريخ مكتوبة كنص، كود من الاسم…")
k[3].metric("محتاج مراجعة", count(kinds.get("محتاج مراجعة", 0)), help="حاجات الأداة مقدرتش تحسمها لوحدها")

st.markdown("#### الأداة صلّحت إيه")
kinds_of_fix = Counter()
for t in fixes:
    m = re.match(r"^(.*) × (\d+)$", t)
    kinds_of_fix[m.group(1) if m else re.sub(r"«.*?»|\(.*?\)", "", t).split("—")[0].strip()] += int(m.group(2)) if m else 1
if kinds_of_fix:
    df = pd.DataFrame(kinds_of_fix.items(), columns=["الإصلاح", "العدد"])
    st.plotly_chart(ranked_bars(df, "الإصلاح", "العدد", fmt=lambda v: f"{v:,.0f}"), width="stretch",
                    config={"displayModeBar": False})

def how_fixes_work(p) -> str:
    """شرح الإصلاحات بكلمات ملف الإعدادات المختار (مش المستخلصات دايماً)."""
    if is_certificates:
        names = "«أسم المشروع»، «رقم المستخلص»، «بيان الأعمال»"
        typo = "«اسم» بدل «أسم» أو «قيمه» بدل «قيمة»"
    else:
        first = [f.labels[0] for f in p.header.values() if f.labels][:3]
        names = "، ".join(f"«{w}»" for w in first)
        typo = "الكلمة اتكتبت بشكل قريب (ه بدل ة، ا بدل أ، ى بدل ي)"
    lines = [f"- **الخانات بالاسم مش بالمكان:** الأداة بتدوّر على {names}… بمطابقة تقريبية (`rapidfuzz`)، "
             f"فلو الشيت اتزق صف أو {typo}، القراءة مش بتبوظ.",
             "- **القيمة في أي مكان جنب الكلمة:** على يمينها، أو تحتها، أو في نفس الخانة («رقم الأمر: 5012»). "
             "ولو الكلمة مش موجودة خالص، بتتقري من مكانها في الشيت النموذج (ولو اتعمل من نموذج).",
             "- **أرقام عربي:** «١٢٥٫٥» ← 125.5",
             "- **رقم مكتوب كنص أو جنبه عملة:** «12,500.5» أو «1,250 ج.م» أو «EGP 1,250» ← رقم",
             "- **تاريخ مكتوب كنص أو كرقم أو باسم الشهر:** «13/08/2025» أو «45882» أو «13 أغسطس 2025» "
             "أو «13-08-25» ← تاريخ حقيقي",
             "- **قيمة مش مفهومة** (زي «حوالي عشرة» في عمود أرقام): مش بتتخمّن — بتطلع «محتاج مراجعة» بمكانها."]
    if p.checks:
        lines.append("- **الفحص:** " + "، و".join(x for x in (
            "رقم المستند المتكرر في أي ملف" if p.checks.get("doc_no") else "",
            "الإجمالي المكتوب اللي مش بيساوي مجموع البنود" if p.checks.get("total") else "") if x) + ".")
    if p.link:
        key = p.header.get(p.link.get("key"))
        by = p.header.get(p.link.get("by_name"))
        sheet = (p.link.get("sheet") or [""])[0]
        if key and by:
            lines.append(f"- **«{key.labels[0]}» مش مكتوب:** بيتجاب من «{by.labels[0]}» من ملف «{sheet}».")
    if is_certificates:
        lines.append("- **الرقم القومي للمقاول:** بيتقرا عشان يتعرف، ومش بيطلع في الناتج خالص.")
    return "\n".join(lines)


with st.expander("كل إصلاح بيتعمل إزاي"):
    st.markdown(how_fixes_work(profile))

st.markdown("#### التفاصيل")
pick = st.pills("النوع", ["اتخطّى", "اتصلّح", "محتاج مراجعة"], selection_mode="multi",
                default=["اتخطّى", "محتاج مراجعة"], label_visibility="collapsed")
view = issues[issues["النوع"].isin(pick)] if pick else issues
st.dataframe(rtl(view), hide_index=True, width="stretch", height=min(520, 38 * len(view) + 40),
             column_config={"المكان": st.column_config.TextColumn(width="large")})
