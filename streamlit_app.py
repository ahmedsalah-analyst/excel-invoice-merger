"""صفحة العرض — دمج فواتير Excel.

    streamlit run streamlit_app.py
"""
import streamlit as st

st.set_page_config(page_title="دمج فواتير Excel", page_icon="📄", layout="wide")

# التنقّل فوق (مش في قائمة جانبية): أوضح على الموبايل ومع الكتابة من اليمين للشمال
nav = st.navigation([
    st.Page("app_pages/tool.py", title="الأداة", icon="🧩", default=True),
    st.Page("app_pages/dashboard.py", title="الداشبورد", icon="📊"),
    st.Page("app_pages/quality.py", title="جودة البيانات", icon="✅"),
], position="top")
nav.run()
st.caption("مشروع بورتفوليو: أداة Python بتجمع مئات شيتات المستخلصات في جدول واحد نضيف، وداشبورد بيحلّله. "
           "كل البيانات المعروضة وهمية.")
