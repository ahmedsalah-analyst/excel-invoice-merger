"""الصفحة 3 — جودة البيانات: كل اللي الأداة اتخطّته أو صلّحته أو محتاج مراجعة، ومكانه بالظبط."""
import re
from collections import Counter

import pandas as pd
import streamlit as st

from app_pages.common import count, current, hero, page_setup, ranked_bars, rtl

page_setup()
items, issues, stats, label = current()
hero("جودة البيانات", "الأداة مش بتسكت على المشاكل: كل شيت اتخطّى، وكل قيمة اتصلّحت، وكل حاجة محتاجة "
     "مراجعة متسجّلة هنا بمكانها (المشروع › الملف › الشيت).", tags=("DATA QUALITY", "RAPIDFUZZ"))

kinds = Counter(issues["النوع"])
fixes = issues[issues["النوع"] == "اتصلّح"]["التفاصيل"]
fixed_values = sum(int(m.group(1)) for m in (re.search(r"× (\d+)$", t) for t in fixes) if m)
k = st.columns(4)
k[0].metric("شيتات اتقرت", count(stats.get("sheets", 0)))
k[1].metric("شيتات اتخطّت", count(kinds.get("اتخطّى", 0)), help="شيت فاضي، أو شيت مش مستخلص (زي شيت ملاحظات)")
k[2].metric("قيم اتصلّحت", count(fixed_values), help="أرقام عربي، أرقام وتواريخ مكتوبة كنص، كود مقاول من الاسم…")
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

with st.expander("كل إصلاح بيتعمل إزاي"):
    st.markdown("""
- **الخانات بالاسم مش بالمكان:** الأداة بتدوّر على «أسم المشروع»، «رقم المستخلص»، «بيان الأعمال»… بمطابقة تقريبية
  (`rapidfuzz`)، فلو الشيت اتزق صف أو اتكتبت «اسم» بدل «أسم» أو «قيمه» بدل «قيمة»، القراءة مش بتبوظ.
- **أرقام عربي:** «١٢٥٫٥» ← 125.5
- **رقم مكتوب كنص:** «12,500.5» ← 12500.5
- **تاريخ مكتوب كنص أو كرقم:** «13/08/2025» أو «45882» أو «١٣/٠٨/٢٠٢٥» ← تاريخ حقيقي
- **كود المقاول مش مكتوب:** بيتجاب من اسم المقاول من ملف «المقاولين».
- **الرقم القومي للمقاول:** بيتقرا عشان يتعرف، ومش بيطلع في الناتج خالص.
""")

st.markdown("#### التفاصيل")
pick = st.pills("النوع", ["اتخطّى", "اتصلّح", "محتاج مراجعة"], selection_mode="multi",
                default=["اتخطّى", "محتاج مراجعة"], label_visibility="collapsed")
view = issues[issues["النوع"].isin(pick)] if pick else issues
st.dataframe(rtl(view), hide_index=True, width="stretch", height=min(520, 38 * len(view) + 40),
             column_config={"المكان": st.column_config.TextColumn(width="large")})
