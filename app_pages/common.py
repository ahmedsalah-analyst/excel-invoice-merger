"""الحاجات المشتركة بين صفحات العرض: الشكل (عربي من اليمين للشمال)، الألوان، شكل الرسوم،
وتشغيل الدمج (العيّنة التجريبية بتتعمل مرة وتتحفظ، والملفات المرفوعة بتتعالج في فولدر مؤقت)."""
from __future__ import annotations

import io
import re
import shutil
import tempfile
import time
import zipfile
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from invoice_merger import merge_folder, write_excel
from invoice_merger.profile import DEFAULT_PROFILE, PROFILES_DIR, Profile, available, load

ROOT = Path(__file__).resolve().parent.parent
MAX_UPLOAD_MB = 50
DEFAULT_SPEC = str(PROFILES_DIR / f"{DEFAULT_PROFILE}.toml")

# ── الألوان (مختبرة لعمى الألوان: ΔE ≥ 9 بين الأقسام) ──
SECTION_COLORS = {"الاعمال التعاقدية": "#2a78d6", "الاعمال الاضافية": "#eb6834", "الخصومات": "#1baf7a"}
ONE_HUE = "#2a78d6"            # الترتيب حسب الحجم: لون واحد
TRACK = "#e8ecf1"
INK, INK_2, MUTED, GRID, AXIS = "#0b0b0b", "#52514e", "#898781", "#e1e0d9", "#c3c2b7"
FONT = "IBM Plex Sans Arabic, system-ui, Segoe UI, sans-serif"

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;500;600;700&display=swap');
html, body, .stApp, .stMarkdown, button, input, textarea, select, [data-testid="stMetric"] {
  font-family: 'IBM Plex Sans Arabic', system-ui, 'Segoe UI', sans-serif !important; }
.stApp { direction: rtl; }
[data-testid="stSidebar"] { direction: rtl; }
[data-testid="stSidebar"][data-collapsed="true"] { display: none !important; }   /* من اليمين للشمال: المقفولة ماتبانش فوق الصفحة */
[data-testid="stMarkdownContainer"], [data-testid="stCaptionContainer"], label, .stAlert { text-align: right; }
[data-testid="stMetricValue"] { font-weight: 700; }
[data-testid="stCode"], [data-testid="stCode"] pre { direction: ltr; text-align: left; }   /* الكود دايماً من الشمال لليمين */
[data-testid="stMetricLabel"] p { color: #52514e; }
.block-container { padding-top: 2.2rem; max-width: 1240px; }
.hero { border-radius: 18px; padding: 26px 28px; color: #fff; margin-bottom: 18px;
        background: linear-gradient(135deg, #6fb3a8 0%, #2f5d77 55%, #172a46 100%); }
.hero h1 { color: #fff; font-size: 1.9rem; margin: 0 0 6px; padding: 0; }
.hero p { color: rgba(255,255,255,.9); margin: 0; font-size: 1.02rem; line-height: 1.8; }
.tags { margin-top: 12px; display: flex; gap: 8px; flex-wrap: wrap; direction: ltr; justify-content: flex-end; }
.tag { font-size: .74rem; font-weight: 700; letter-spacing: .04em; padding: 3px 10px; border-radius: 6px;
       background: rgba(255,255,255,.16); color: #fff; border: 1px solid rgba(255,255,255,.25); }
.note { background: #f3f6fa; border-radius: 10px; padding: 10px 14px; color: #52514e; font-size: .92rem; line-height: 1.8; }
.step { display: inline-flex; width: 26px; height: 26px; border-radius: 50%; align-items: center; justify-content: center;
        background: #2f5d77; color: #fff; font-weight: 700; margin-left: 8px; font-size: .9rem; }
</style>
"""


def page_setup():
    st.markdown(CSS, unsafe_allow_html=True)


def hero(title: str, text: str, tags=("PYTHON", "PANDAS", "OPENPYXL", "RAPIDFUZZ", "ETL")):
    chips = "".join(f'<span class="tag">{t}</span>' for t in tags)
    st.markdown(f'<div class="hero"><h1>{title}</h1><p>{text}</p><div class="tags">{chips}</div></div>',
                unsafe_allow_html=True)


# ── أرقام بالعربي المصري ──
def money(v: float) -> str:
    a = abs(v)
    if a >= 1_000_000:
        return f"{v / 1_000_000:,.1f} مليون"
    if a >= 1_000:
        return f"{v / 1_000:,.0f} ألف"
    return f"{v:,.0f}"


def millions(v: float) -> str:
    """للأرقام الكبيرة في الكروت — الوحدة («مليون جنيه») بتتكتب في العنوان."""
    return f"{v / 1_000_000:,.1f}"


def rtl(df: pd.DataFrame) -> pd.DataFrame:
    """الجداول الصغيرة: أول عمود على اليمين زي القراية."""
    return df[df.columns[::-1]]


def count(v: int) -> str:
    return f"{v:,}"


# ── ملفات الإعدادات والبيانات التجريبية ──
def profiles() -> dict:
    """{الاسم: المسار} لملفات الإعدادات الجاهزة — المستخلصات الأول."""
    found = available()
    first = {n: path for n, path in found.items() if Path(path).stem == DEFAULT_PROFILE}
    return {**first, **{n: path for n, path in found.items() if n not in first}}


def sample_paths(p: Profile):
    """(فولدر البيانات التجريبية، الملف المرجعي) لملف الإعدادات ده، أو (None, None)."""
    folder = ROOT / p.sample if p.sample else None
    ref = ROOT / p.reference if p.reference else None
    if folder is None or not folder.is_dir():
        return None, None
    return folder, (ref if ref and ref.exists() else None)


# ── تشغيل الدمج ──
@st.cache_data(show_spinner=False)
def sample_result(spec: str = DEFAULT_SPEC):
    p = load(spec)
    folder, ref = sample_paths(p)
    res = merge_folder(folder, ref, p)
    res.stats["profile_spec"] = spec
    return res.items, res.issues, res.stats


def fixed_values(issues: pd.DataFrame) -> int:
    """عدد القيم اللي اتصلّحت — كل سطر «اتصلّح» في التقرير بيبقى لشيت واحد وآخره «× العدد»."""
    fixes = issues[issues["النوع"] == "اتصلّح"]["التفاصيل"]
    return sum(int(m.group(1)) if m else 1 for m in (re.search(r"× (\d+)$", t) for t in fixes))


def profile_of(stats: dict) -> Profile:
    """ملف الإعدادات اللي الدمج ده اتعمل بيه (جاهز أو خاص بالمستخدم)."""
    try:
        return load(stats.get("profile_spec") or DEFAULT_SPEC)
    except Exception:  # noqa: BLE001 — لو حاجة غريبة نرجع للمستخلصات
        return load(DEFAULT_SPEC)


def current():
    """(items, issues, stats, المصدر) — آخر دمج اتعمل في الجلسة، وإلا عيّنة المستخلصات التجريبية."""
    if "result" in st.session_state:
        return st.session_state["result"]
    items, issues, stats = sample_result()
    return items, issues, stats, "البيانات التجريبية — مستخلصات"


def run_merge(folder: Path, reference: Path | None, label: str, spec: str = DEFAULT_SPEC):
    bar = st.progress(0.0, text="بنجهّز…")
    t = time.perf_counter()

    def progress(i, n, rel):
        bar.progress(i / n, text=f"ملف {i} من {n}: {Path(rel).name[:70]}")

    res = merge_folder(folder, reference, load(spec), progress=progress)
    secs = time.perf_counter() - t
    bar.empty()
    res.stats["seconds"] = round(secs, 1)
    res.stats["profile_spec"] = spec
    st.session_state["result"] = (res.items, res.issues, res.stats, label)
    return res, secs


def unpack_upload(zip_file, contractors_file):
    """يفك الـ zip في فولدر مؤقت (ملفات Excel بس، من غير مسارات خطر) — يرجّع (فولدر، الملف المرجعي، tmp)."""
    tmp = Path(tempfile.mkdtemp(prefix="merge_"))
    with zipfile.ZipFile(zip_file) as z:
        total = 0
        for info in z.infolist():
            name = info.filename.replace("\\", "/")
            if info.is_dir() or not name.lower().endswith(".xlsx") or name.startswith("/") or ".." in name.split("/"):
                continue
            total += info.file_size
            if total > MAX_UPLOAD_MB * 1024 * 1024 * 4:
                raise ValueError("الملفات بعد فك الضغط كبيرة أوي")
            target = tmp / "data" / name
            target.parent.mkdir(parents=True, exist_ok=True)
            with z.open(info) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)
    contractors = None
    if contractors_file is not None:
        contractors = tmp / "contractors.xlsx"
        contractors.write_bytes(contractors_file.getvalue())
    return tmp / "data", contractors, tmp


@st.cache_data(show_spinner=False)
def excel_bytes(items: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    write_excel(items, buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def issues_bytes(issues: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        issues.to_excel(xw, index=False, sheet_name="المشاكل")
        xw.sheets["المشاكل"].sheet_view.rightToLeft = True
    return buf.getvalue()


# ── شكل الرسوم ──
def style(fig: go.Figure, height: int = 340, legend: bool = False) -> go.Figure:
    fig.update_layout(
        height=height, margin=dict(l=8, r=8, t=8, b=8), font=dict(family=FONT, color=INK_2, size=13),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="#fcfcfb", showlegend=legend, bargap=0.28,
        hoverlabel=dict(font=dict(family=FONT, size=13), bgcolor="#ffffff", bordercolor=GRID),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=None,
                    font=dict(color=INK_2)),
        barcornerradius=4,
    )
    fig.update_xaxes(gridcolor=GRID, linecolor=AXIS, zerolinecolor=AXIS, tickfont=dict(color=MUTED), title=None)
    fig.update_yaxes(gridcolor=GRID, linecolor=AXIS, zerolinecolor=AXIS, tickfont=dict(color=INK_2), title=None)
    return fig


def ranked_bars(df: pd.DataFrame, label: str, value: str, height: int | None = None, fmt=money) -> go.Figure:
    """أعمدة أفقية مترتبة (الأكبر فوق)، بلون واحد، وبتكبر من اليمين للشمال زي القراية."""
    d = df.sort_values(value, ascending=True)
    fig = go.Figure(go.Bar(
        x=d[value], y=d[label], orientation="h", marker_color=ONE_HUE,
        text=[fmt(v) for v in d[value]], textposition="auto", cliponaxis=False,
        insidetextfont=dict(color="#ffffff"), outsidetextfont=dict(color=INK_2),
        hovertemplate="%{y}<br>%{x:,.0f}<extra></extra>"))
    style(fig, height or max(220, 34 * len(d) + 40))
    top = float(d[value].max()) if len(d) else 1.0
    fig.update_xaxes(range=[top * 1.45, 0], showticklabels=False, showgrid=False)    # مساحة للرقم جنب أطول عمود
    fig.update_yaxes(side="right", ticksuffix="  ")
    return fig
