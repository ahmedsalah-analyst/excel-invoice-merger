"""الصفحة 2 — الداشبورد: بيحلّل الجدول اللي الأداة طلّعته."""
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from app_pages.common import (INK_2, SECTION_COLORS, TRACK, count, current, hero, millions, money, page_setup,
                              ranked_bars, rtl, style)

page_setup()
items, issues, stats, label = current()
if stats.get("kind", "certificates") != "certificates":
    from app_pages.explore import explore      # أي شكل تاني: تحليل عام حسب أعمدة ملف الإعدادات
    explore(items, stats, label)
    st.stop()
hero("داشبورد المستخلصات", f"تحليل الجدول المجمّع ({label}): قيمة الأعمال حسب الشهر والمشروع والمقاول والنشاط، "
     "ونسبة المنفّذ من كل عقد. الخصومات بتتطرح من القيمة.", tags=("PLOTLY", "STREAMLIT", "PANDAS"))
if items.empty:
    st.info("مفيش بيانات — اجمع الملفات الأول من صفحة «الأداة».")
    st.stop()

df = items.copy()
df["تاريخ المستخلص"] = pd.to_datetime(df["تاريخ المستخلص"])
sign = df["كود القسم"].map({3: -1}).fillna(1)
df["القيمة"] = df["الإجمالي - حالية"].fillna(0) * sign
df["شامل الضريبة"] = df["الاجمالي شامل ضريبة القيمة المضافة"].fillna(0) * sign
df["المقاول"] = df["اسم المقاول"].str.split("-", n=1).str[-1].str.strip()
df["المشروع"] = df["اسم المشروع"]

# ── الفلاتر: صف واحد فوق كل الرسوم ──
f1, f2, f3, f4 = st.columns([1.1, 1.3, 0.9, 1.4])
projects = f1.multiselect("المشروع", sorted(df["المشروع"].unique()), placeholder="كل المشاريع")
contractors = f2.multiselect("المقاول", sorted(df["المقاول"].unique()), placeholder="كل المقاولين")
sections = f3.multiselect("القسم", list(SECTION_COLORS), placeholder="كل الأقسام")
lo, hi = df["تاريخ المستخلص"].min().date(), df["تاريخ المستخلص"].max().date()
period = f4.date_input("الفترة", (lo, hi), min_value=lo, max_value=hi, format="DD/MM/YYYY")
if projects:
    df = df[df["المشروع"].isin(projects)]
if contractors:
    df = df[df["المقاول"].isin(contractors)]
if sections:
    df = df[df["القسم"].isin(sections)]
if isinstance(period, tuple) and len(period) == 2:
    df = df[(df["تاريخ المستخلص"].dt.date >= period[0]) & (df["تاريخ المستخلص"].dt.date <= period[1])]
if df.empty:
    st.warning("مفيش بيانات بالفلاتر دي.")
    st.stop()

# ── الأرقام الرئيسية ──
certs = df.groupby(["كود المشروع", "كود المقاول", "رقم المستخلص"]).ngroups
k = st.columns(5)
k[0].metric("صافي الأعمال (مليون ج)", millions(df["القيمة"].sum()), help="مجموع «الإجمالي - حالية»، والخصومات بالسالب")
k[1].metric("شامل الضريبة (مليون ج)", millions(df["شامل الضريبة"].sum()),
            help="بعد خصم 1% ضريبة خصم وإضافة 14% قيمة مضافة للخاضعين")
k[2].metric("المستخلصات", count(certs))
k[3].metric("المقاولين", count(df["كود المقاول"].nunique()))
k[4].metric("الخصومات (مليون ج)", millions(-df.loc[df["كود القسم"] == 3, "القيمة"].sum()))

# ── شهرياً حسب القسم ──
st.markdown("#### قيمة المستخلصات شهرياً")
monthly = (df.assign(الشهر=df["تاريخ المستخلص"].dt.to_period("M").dt.to_timestamp())
             .groupby(["الشهر", "القسم"])["القيمة"].sum().reset_index())
fig = go.Figure()
for sec, color in SECTION_COLORS.items():
    d = monthly[monthly["القسم"] == sec]
    if d.empty:
        continue
    fig.add_bar(x=d["الشهر"], y=d["القيمة"], name=sec, marker_color=color, marker_line=dict(color="#fcfcfb", width=1),
                hovertemplate="%{x|%m/%Y}<br>" + sec + ": %{y:,.0f}<extra></extra>")
style(fig, 340, legend=True)
fig.update_layout(barmode="relative")
fig.update_xaxes(tickformat="%m/%Y", dtick="M3")
fig.update_yaxes(tickformat="~s")
st.plotly_chart(fig, width="stretch", config={"displayModeBar": False})

# ── المشاريع + توزيع الأقسام ──
c1, c2 = st.columns([1, 1])
with c1:
    st.markdown("#### حسب المشروع")
    by_p = df.groupby("المشروع", as_index=False)["القيمة"].sum()
    st.plotly_chart(ranked_bars(by_p, "المشروع", "القيمة"), width="stretch", config={"displayModeBar": False})
with c2:
    st.markdown("#### توزيع الأعمال على الأقسام")
    split = df.groupby("القسم")["الإجمالي - حالية"].sum().reindex(list(SECTION_COLORS)).dropna()
    total = split.sum()
    seg = go.Figure()
    for sec, v in split.items():
        share = v / total if total else 0
        seg.add_bar(x=[v], y=[""], orientation="h", name=sec, marker_color=SECTION_COLORS[sec],
                    marker_line=dict(color="#fcfcfb", width=2),
                    text=[f"{share:.0%}" if share >= 0.06 else ""], textposition="inside",
                    insidetextfont=dict(color="#ffffff", size=15),
                    hovertemplate=sec + ": %{x:,.0f}<extra></extra>")
    style(seg, 150, legend=True)
    seg.update_layout(barmode="stack", barcornerradius=0)
    seg.update_xaxes(visible=False, autorange="reversed")
    seg.update_yaxes(visible=False)
    st.plotly_chart(seg, width="stretch", config={"displayModeBar": False})
    st.caption("  ·  ".join(f"{s}: {money(v)}" for s, v in split.items()))

# ── المقاولين + الأنشطة ──
c3, c4 = st.columns([1, 1])
with c3:
    st.markdown("#### أعلى 10 مقاولين")
    by_c = df.groupby("المقاول", as_index=False)["القيمة"].sum().nlargest(10, "القيمة")
    st.plotly_chart(ranked_bars(by_c, "المقاول", "القيمة"), width="stretch", config={"displayModeBar": False})
with c4:
    st.markdown("#### حسب النشاط")
    by_a = df.groupby("النشاط", as_index=False)["القيمة"].sum()
    st.plotly_chart(ranked_bars(by_a, "النشاط", "القيمة"), width="stretch", config={"displayModeBar": False})

# ── نسبة المنفّذ من كل عقد (آخر مستخلص) ──
st.markdown("#### المنفّذ من الأعمال التعاقدية لكل عقد (حتى آخر مستخلص)")
contractual = df[df["كود القسم"] == 1]
last = contractual.loc[contractual.groupby(["كود المشروع", "كود المقاول"])["رقم المستخلص"].transform("max")
                       == contractual["رقم المستخلص"]]
last = last.assign(تراكمي=last["الإجمالي - إجمالية"].fillna(0))
prog = (last.groupby(["كود المشروع", "المقاول"])
            .agg(تراكمي=("تراكمي", "sum"), التعاقد=("قيمة التعاقد", "first"), آخر_مستخلص=("رقم المستخلص", "first"))
            .reset_index())
prog["النسبة"] = (prog["تراكمي"] / prog["التعاقد"]).clip(lower=0)
prog["الاسم"] = prog["المقاول"] + " · " + prog["كود المشروع"].astype(str)
top = prog.nlargest(12, "التعاقد").sort_values("النسبة")
meter = go.Figure()
meter.add_bar(x=[1] * len(top), y=top["الاسم"], orientation="h", marker_color=TRACK, hoverinfo="skip", width=0.5)
meter.add_bar(x=top["النسبة"].clip(upper=1), y=top["الاسم"], orientation="h", marker_color=SECTION_COLORS["الاعمال التعاقدية"],
              width=0.5, text=[f"{p:.0%}" for p in top["النسبة"]], textposition="outside", cliponaxis=False,
              textfont=dict(color=INK_2), customdata=top[["تراكمي", "التعاقد", "آخر_مستخلص"]],
              hovertemplate="%{y}<br>المنفّذ %{customdata[0]:,.0f} من %{customdata[1]:,.0f}"
                            "<br>آخر مستخلص رقم %{customdata[2]}<extra></extra>")
style(meter, max(260, 30 * len(top) + 40))
meter.update_layout(barmode="overlay")
meter.update_xaxes(range=[1.18, 0], showticklabels=False, showgrid=False)
meter.update_yaxes(side="right", ticksuffix="  ")
st.plotly_chart(meter, width="stretch", config={"displayModeBar": False})
st.caption("أكبر 12 عقد بالقيمة. النسبة = إجمالي الأعمال التعاقدية في آخر مستخلص ÷ قيمة التعاقد "
           "(الأعمال الإضافية بره العقد الأصلي فمش محسوبة).")

with st.expander("الأرقام في جدول"):
    table = (df.groupby(["المشروع", "المقاول"])
               .agg(مستخلصات=("رقم المستخلص", "nunique"), بنود=("id", "count"),
                    صافي_القيمة=("القيمة", "sum"), شامل_الضريبة=("شامل الضريبة", "sum"))
               .reset_index().sort_values("صافي_القيمة", ascending=False))
    st.dataframe(rtl(table), hide_index=True, width="stretch",
                 column_config={"صافي_القيمة": st.column_config.NumberColumn("صافي القيمة", format="localized"),
                                "شامل_الضريبة": st.column_config.NumberColumn("شامل الضريبة", format="localized")})
