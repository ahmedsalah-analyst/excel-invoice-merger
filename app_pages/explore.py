"""تحليل عام لأي شكل (غير المستخلصات): القياس والتقسيم بيتختاروا من أعمدة ملف الإعدادات."""
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from app_pages.common import ONE_HUE, count, hero, money, ranked_bars, rtl, style
from invoice_merger.profile import load


def _columns(items: pd.DataFrame, spec):
    """(قياسات، تقسيمات، عمود التاريخ) — من ملف الإعدادات لو موجود، وإلا من أنواع الأعمدة."""
    if spec:
        p = load(spec)
        measures = [f.column for f in p.columns.values() if f.type in ("number", "int") and f.column]
        for t in p.triples.values():
            measures += [c for c in t.columns.values() if c]
        dims = ([p.folder_column] if p.folder_column else [])
        dims += [f.column for f in p.header.values() if f.type == "text" and f.column]
        dims += [p.link["column"]] if p.link and p.link.get("column") else []
        dims += [c for c in p.section_columns[1:] if c] + (list(p.groups["columns"]) if p.groups else [])
        dims += [f.column for f in p.columns.values() if f.type == "text" and f.column]
        date = next((f.column for f in p.header.values() if f.type == "date" and f.column), None)
    else:
        measures = [c for c in items.select_dtypes("number").columns if c != "id"]
        dims = [c for c in items.select_dtypes(exclude="number").columns if c != "مكان الملف"]
        date = next((c for c in items.columns if str(c).startswith("تاريخ")), None)
    measures = [c for c in dict.fromkeys(measures) if c in items.columns and items[c].notna().any()]
    dims = [c for c in dict.fromkeys(dims) if c in items.columns and 1 < items[c].nunique() <= 500]
    return measures, dims, (date if date in items.columns else None)


def explore(items: pd.DataFrame, stats: dict, label: str):
    hero(f"تحليل — {stats.get('profile', '')}", f"تحليل عام للجدول المجمّع ({label}). اختار القياس وهتقسّمه بإيه — "
         "الأعمدة جاية من ملف الإعدادات.", tags=("PLOTLY", "STREAMLIT", "PANDAS"))
    if items.empty:
        st.info("مفيش بيانات — اجمع الملفات الأول من صفحة «الأداة».")
        return
    measures, dims, date = _columns(items, stats.get("profile_spec"))
    if not measures or not dims:
        st.info("الجدول ده مفيهوش أعمدة أرقام وتقسيمات كفاية للتحليل — شوف الجدول نفسه في صفحة «الأداة».")
        return
    df = items.copy()
    c1, c2, c3 = st.columns([1, 1, 1.4])
    measure = c1.selectbox("القياس", measures, index=len(measures) - 1)
    dim = c2.selectbox("التقسيم", dims)
    first_dim = dims[0]
    keep = c3.multiselect(first_dim, sorted(df[first_dim].dropna().astype(str).unique()), placeholder="الكل")
    if keep:
        df = df[df[first_dim].astype(str).isin(keep)]
    df[measure] = pd.to_numeric(df[measure], errors="coerce")
    sheets = df["مكان الملف"].str.extract(r"^(.*) \(صف")[0].nunique()

    k = st.columns(4)
    k[0].metric(f"مجموع «{measure}»", money(df[measure].sum()))
    k[1].metric("سطور", count(len(df)))
    k[2].metric("شيتات", count(sheets))
    k[3].metric(f"عدد «{dim}»", count(df[dim].nunique()))

    a, b = st.columns(2)
    with a:
        st.markdown(f"#### «{measure}» حسب «{dim}»")
        by = df.groupby(dim, as_index=False)[measure].sum().nlargest(12, measure)
        st.plotly_chart(ranked_bars(by, dim, measure), width="stretch", config={"displayModeBar": False})
    with b:
        other = next((d for d in dims if d not in (dim, first_dim) and df[d].nunique() > 2), None)
        if other:
            st.markdown(f"#### أعلى 10 «{other}»")
            top = df.groupby(other, as_index=False)[measure].sum().nlargest(10, measure)
            st.plotly_chart(ranked_bars(top, other, measure), width="stretch", config={"displayModeBar": False})
    if date:
        st.markdown(f"#### «{measure}» شهرياً")
        d = pd.to_datetime(df[date], errors="coerce")
        monthly = df.assign(_m=d.dt.to_period("M").dt.to_timestamp()).groupby("_m")[measure].sum().reset_index()
        fig = go.Figure(go.Bar(x=monthly["_m"], y=monthly[measure], marker_color=ONE_HUE,
                               hovertemplate="%{x|%m/%Y}<br>%{y:,.0f}<extra></extra>"))
        style(fig, 320)
        fig.update_xaxes(tickformat="%m/%Y", dtick="M1")
        fig.update_yaxes(tickformat="~s")
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False})
    with st.expander("الأرقام في جدول"):
        table = df.groupby(dim).agg(سطور=(measure, "size"), المجموع=(measure, "sum")).reset_index()
        st.dataframe(rtl(table.sort_values("المجموع", ascending=False)), hide_index=True, width="stretch",
                     column_config={"المجموع": st.column_config.NumberColumn(format="localized")})
