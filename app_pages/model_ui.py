"""«من ملف نموذج»: المستخدم يرفع ملفاته، يختار منها شيت نموذج، ويعلّم على اللي محتاجه —
والأداة تكتب ملف الإعدادات من العلامات (invoice_merger.learn).

model_flow(step) بيرسم الخطوات ويرجّع (نص ملف الإعدادات، ملف الـ zip، الملف المرجعي)."""
from __future__ import annotations

import io
import re
import shutil
import tempfile
import zipfile
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.utils import column_index_from_string, get_column_letter

from invoice_merger import merge_folder
from invoice_merger.learn import Draft, detect, restore, to_toml
from invoice_merger.profile import ProfileError
from invoice_merger.sheet import _empty

PARTS = {"header": "فوق الجدول", "footer": "تحت الجدول"}
ROW = "صف"
_SPLIT = re.compile(r"[،,؛;\n]+")


def _step(n: int, title: str):
    st.markdown(f'<span class="step">{n}</span> **{title}**', unsafe_allow_html=True)


# ── قراية الـ zip من الذاكرة (من غير ما نفكه لحد الدمج) ─────────────────
@st.cache_data(show_spinner=False, max_entries=4)
def _zip_names(file_id: str, _data: bytes) -> list:
    with zipfile.ZipFile(io.BytesIO(_data)) as z:
        names = [i.filename for i in z.infolist() if not i.is_dir() and i.filename.lower().endswith(".xlsx")]
    return sorted(n for n in names if not Path(n).name.startswith("~$"))


def _member(data: bytes, name: str) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return z.read(name)


def _workbook(data: bytes):
    return openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)


@st.cache_data(show_spinner=False, max_entries=8)
def _sheets(file_id: str, name: str, _data: bytes):
    """(أسامي الشيتات، أول شيت فيه جدول)."""
    wb = _workbook(_data)
    try:
        names = wb.sheetnames
        first = next((i for i, ws in enumerate(wb.worksheets) if detect(ws).table_row is not None), 0)
        return names, first
    finally:
        wb.close()


def _ref_columns(data: bytes) -> dict:
    """{الشيت: [عناوين الصف الأول]} في الملف المرجعي."""
    wb = _workbook(data)
    try:
        out = {}
        for ws in wb.worksheets:
            first = next(ws.iter_rows(max_row=1, values_only=True), ())
            out[ws.title] = [str(v).strip() for v in first if v is not None and str(v).strip()]
        return out
    finally:
        wb.close()


# ── عرض الشيت ────────────────────────────────────────────────────────────
def _grid_frame(grid) -> pd.DataFrame:
    rows = [r for r, row in enumerate(grid) if any(not _empty(v) for v in row)]
    cols = [c for c in range(len(grid[0]) if grid else 0) if any(not _empty(row[c]) for row in grid)]
    last_r, last_c = (rows[-1] + 1 if rows else 1), (cols[-1] + 1 if cols else 1)

    def show(v):
        if _empty(v):
            return ""
        if hasattr(v, "strftime"):
            return v.strftime("%d/%m/%Y")
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v)

    df = pd.DataFrame([[show(v) for v in row[:last_c]] for row in grid[:last_r]],
                      columns=[get_column_letter(c + 1) for c in range(last_c)], dtype=object)
    df.insert(0, ROW, range(1, last_r + 1))
    return df[df.columns[::-1]]                      # من اليمين للشمال: رقم الصف ثم A ثم B…


def _value(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


# ── العلامات ↔ جداول قابلة للتعديل ───────────────────────────────────────
def _fields_frame(d: Draft) -> pd.DataFrame:
    rows = [{"key": c.key, "✔": c.use, "مكانها": PARTS[c.part], "الكلمة في الشيت": c.label,
             "القيمة في النموذج": _value(c.value), "اسم العمود في الناتج": c.name or c.label,
             "لازم تكون موجودة": c.required if c.part == "header" else False,
             "كلمات تانية": "، ".join(c.extra)} for c in d.header + d.footer]
    return pd.DataFrame(rows, columns=["key", "✔", "مكانها", "الكلمة في الشيت", "القيمة في النموذج",
                                       "اسم العمود في الناتج", "لازم تكون موجودة", "كلمات تانية"])


def _columns_frame(d: Draft) -> pd.DataFrame:
    rows = [{"key": c.key, "✔": c.use, "عنوان العمود": c.label, "أول قيمة": _value(c.value),
             "اسم العمود في الناتج": c.name or c.label, "كلمات تانية": "، ".join(c.extra)} for c in d.columns]
    return pd.DataFrame(rows, columns=["key", "✔", "عنوان العمود", "أول قيمة", "اسم العمود في الناتج", "كلمات تانية"])


def _apply(d: Draft, df: pd.DataFrame):
    for _, row in df.iterrows():
        c = d.get(row["key"])
        if c is None:
            continue
        c.use = bool(row["✔"])
        c.name = str(row["اسم العمود في الناتج"] or "").strip() or c.label
        c.extra = [w.strip() for w in _SPLIT.split(str(row["كلمات تانية"] or "")) if w.strip()]
        if "لازم تكون موجودة" in row:
            c.required = bool(row["لازم تكون موجودة"]) and c.part == "header"


def _bump():
    st.session_state["marks_ver"] = st.session_state.get("marks_ver", 0) + 1


def _label(d: Draft, key) -> str:
    c = d.get(key) if key else None
    return "—" if c is None else f"{c.name or c.label}"


# ── الخطوات ──────────────────────────────────────────────────────────────
def model_flow(step: int):
    _step(step, "الملفات اللي هتتجمع")
    st.markdown('<div class="note">ارفع ملف <b>zip</b> فيه ملفات Excel (ممكن تبقى في فولدرات)، ومعاه الملف '
                'المرجعي لو عايز الربط بالكود. الملفات بتتعالج في الذاكرة وبتتمسح بعد الدمج.</div>',
                unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    up_zip = c1.file_uploader("الفولدرات (zip)", type=["zip"], key="model_zip")
    up_ref = c2.file_uploader("الملف المرجعي (اختياري)", type=["xlsx"], key="model_ref")
    if not up_zip:
        st.info("ارفع ملف الـ zip الأول، وبعدين اختار منه شيت يبقى هو النموذج.")
        st.stop()
    data = up_zip.getvalue()
    try:
        names = _zip_names(up_zip.file_id, data)
    except zipfile.BadZipFile:
        st.error("ملف الـ zip ده مش سليم.")
        st.stop()
    if not names:
        st.error("مفيش ملفات Excel (.xlsx) جوّه الـ zip.")
        st.stop()

    # ── شيت النموذج ──
    _step(step + 1, "شيت النموذج والعلامات")
    c1, c2 = st.columns(2)
    top = names[0].split("/")[0] + "/" if all(n.startswith(names[0].split("/")[0] + "/") for n in names) else ""
    shown = {n: n[len(top):].replace("/", " › ") for n in names}      # الفولدر جوّه الاسم: ملفين بنفس الاسم مايتلخبطوش
    fname = c1.selectbox("الملف النموذج", names, format_func=shown.get)
    member = _member(data, fname)
    sheets, first = _sheets(up_zip.file_id, fname, member)
    sname = c2.selectbox("الشيت", sheets, index=first)
    saved = st.file_uploader("عندي إعدادات محفوظة (اختياري) — ارفع الملف اللي نزّلته قبل كده والعلامات ترجع",
                             type=["toml"], key="model_saved")
    key = (up_zip.file_id, fname, sname, saved.file_id if saved else None)
    if st.session_state.get("draft_key") != key:
        wb = _workbook(member)
        try:
            d = detect(wb[sname])
        finally:
            wb.close()
        if saved:
            try:
                restore(d, saved.getvalue().decode("utf-8-sig"))
            except ProfileError as e:
                st.error(f"ملف الإعدادات المحفوظ: {e}")
        st.session_state["draft"], st.session_state["draft_key"] = d, key
        _bump()
    d: Draft = st.session_state["draft"]
    ver = st.session_state["marks_ver"]
    if d.table_row is None:
        st.warning("الشيت ده مفيهوش جدول بنود واضح (صف عناوين وتحته سطور أرقام). اختار شيت تاني.")

    st.caption("علّم ✔ على اللي محتاجه في الناتج، وغيّر اسم العمود لو عايز. «لازم تكون موجودة» = الشيت "
               "مش هيتحسب من غيرها (كده شيتات الملخص والملاحظات بتتخطّى). «كلمات تانية» = لو ملفات تانية "
               "كاتبة نفس الكلمة بشكل مختلف (افصل بينهم بـ «،»).")
    base = st.session_state.setdefault("marks_base", {})
    if base.get("ver") != ver:                       # الجداول بتتبني مرة لكل نسخة علامات (والتعديلات فوقها)
        base.clear()
        f, c = _fields_frame(d), _columns_frame(d)
        base.update(ver=ver, fields=f[f.columns[::-1]], cols=c[c.columns[::-1]])     # أول عمود على اليمين
    fields = st.data_editor(
        base["fields"], key=f"fields_{ver}", hide_index=True, width="stretch", disabled=[
            "مكانها", "الكلمة في الشيت", "القيمة في النموذج"],
        column_config={"key": None, "✔": st.column_config.CheckboxColumn(width="small"),
                       "لازم تكون موجودة": st.column_config.CheckboxColumn()})
    _apply(d, fields)
    st.markdown("**أعمدة جدول البنود**")
    cols = st.data_editor(base["cols"], key=f"cols_{ver}", hide_index=True, width="stretch",
                          disabled=["عنوان العمود", "أول قيمة"],
                          column_config={"key": None, "✔": st.column_config.CheckboxColumn(width="small")})
    _apply(d, cols)

    # ── الشيت نفسه: اضغط على خانة لو حاجة مش في اللستة ──
    with st.expander("حاجة مش في اللستة؟ اضغط على خانتها في الشيت"):
        event = st.dataframe(_grid_frame(d.grid), key=f"grid_{ver}", on_select="rerun", hide_index=True,
                             selection_mode="single-cell", height=360,
                             column_config={ROW: st.column_config.NumberColumn(width="small")})
        cells = event.selection.cells if event and event.selection else []
        cells = [x for x in cells if x[1] != ROW]
        if cells:
            r, col = cells[0][0], column_index_from_string(cells[0][1]) - 1
            info = d.preview(r, col)
            st.markdown(f"الخانة **{info['at']}**: «{_value(info['value'])}» — هتتضاف **"
                        f"{ {'header': 'فوق الجدول', 'footer': 'تحت الجدول', 'column': 'عمود في الجدول'}[info['part']] }**")
            name = st.text_input("اسمها (الكلمة اللي جنبها في الشيت)", info["label"], key=f"cell_label_{ver}")
            if st.button("ضيف الخانة دي", key=f"add_{ver}"):
                if not name.strip():
                    st.warning("اكتب اسم للخانة الأول.")
                else:
                    d.add_cell(r, col, name)
                    _bump()
                    st.rerun()

    # ── الفحص ──
    with st.expander("الفحص (اختياري): أرقام متكررة، وإجمالي مش بيساوي مجموع البنود"):
        nums = [c.key for c in d.header + d.footer if c.type in ("number", "int")]
        line = [c.key for c in d.columns if c.type in ("number", "int")]
        fmt = lambda k: _label(d, k)                                         # noqa: E731
        c1, c2 = st.columns(2)
        doc = c1.selectbox("رقم المستند", [None] + [c.key for c in d.header], format_func=fmt,
                           index=([None] + [c.key for c in d.header]).index(d.checks.get("doc_no"))
                           if d.checks.get("doc_no") in [c.key for c in d.header] else 0, key=f"doc_{ver}")
        total = c2.selectbox("الإجمالي", [None] + nums, format_func=fmt,
                             index=([None] + nums).index(d.checks.get("total")) if d.checks.get("total") in nums else 0,
                             key=f"total_{ver}")
        line_total = c1.selectbox("عمود قيمة الصنف", [None] + line, format_func=fmt,
                                  index=([None] + line).index(d.checks.get("line_total"))
                                  if d.checks.get("line_total") in line else 0, key=f"line_{ver}")
        plus = c2.multiselect("بيتضاف على مجموع البنود (زي الضريبة)", [k for k in nums if k != total],
                              default=[k for k in d.checks.get("plus", ()) if k in nums and k != total],
                              format_func=fmt, key=f"plus_{ver}", placeholder="اختار (اختياري)")
        d.checks = {"doc_no": doc, "total": total, "line_total": line_total, "plus": tuple(plus)}
        if bool(total) != bool(line_total):
            st.warning("عشان فحص الإجمالي يشتغل، اختار «الإجمالي» و«عمود قيمة الصنف» الاتنين.")
            d.checks["total"] = d.checks["line_total"] = None
            d.checks["plus"] = ()

    # ── الربط بملف مرجعي ──
    with st.expander("الربط بملف مرجعي (اختياري): الكود ← الاسم الرسمي"):
        if not up_ref:
            if d.link and d.link.get("key"):
                st.caption(f"فيه ربط محفوظ بشيت «{d.link['sheet']}» — ارفع الملف المرجعي فوق عشان يشتغل أو تعدّله.")
            else:
                st.caption("ارفع الملف المرجعي فوق (جنب الـ zip) عشان تربط.")
        else:
            ref = _ref_columns(up_ref.getvalue())
            on = st.checkbox("اربط بالملف ده", value=bool(d.link), key=f"link_on_{ver}")
            if on and ref:
                lk = d.link or {}
                header_keys = [c.key for c in d.header]
                c1, c2 = st.columns(2)
                sheet = c1.selectbox("الشيت في الملف المرجعي", list(ref), key=f"lsheet_{ver}",
                                     index=list(ref).index(lk["sheet"]) if lk.get("sheet") in ref else 0)
                heads = ref[sheet] or ["—"]
                key_col = c1.selectbox("عمود الكود", heads, key=f"lkeycol_{ver}",
                                       index=heads.index(lk["key_column"]) if lk.get("key_column") in heads else 0)
                name_col = c1.selectbox("عمود الاسم", heads, key=f"lnamecol_{ver}",
                                        index=heads.index(lk["name_column"]) if lk.get("name_column") in heads
                                        else min(1, len(heads) - 1))
                kfield = c2.selectbox("الكود في الشيت", header_keys, format_func=fmt, key=f"lkey_{ver}",
                                      index=header_keys.index(lk["key"]) if lk.get("key") in header_keys else 0)
                by = c2.selectbox("لو الكود مش مكتوب، دوّر بالاسم من", [None] + header_keys, format_func=fmt,
                                  key=f"lby_{ver}", index=([None] + header_keys).index(lk.get("by_name"))
                                  if lk.get("by_name") in header_keys else 0)
                out = c2.text_input("اسم العمود في الناتج", lk.get("column") or f"{name_col} (من الملف المرجعي)",
                                    key=f"lout_{ver}")
                d.link = {"sheet": sheet, "key": kfield, "key_column": key_col, "name_column": name_col,
                          "by_name": by, "column": out}
            else:
                d.link = None

    # ── ملف الإعدادات: جرّب واحفظ ──
    name = st.text_input("اسم الشكل (بيظهر في التقارير)", "شكل ملفاتي", key="model_name")
    try:
        text = to_toml(d, name.strip() or "شكل ملفاتي", f"{fname.split('/')[-1]} › {sname}")
    except ProfileError as e:
        st.error(f"العلامات ناقصة: {e}")
        st.stop()
    c1, c2 = st.columns(2)
    trial = c1.button("جرّب على النموذج", width="stretch")
    c2.download_button("⬇ تحميل الإعدادات (عشان تستخدمها تاني)", text.encode("utf-8"),
                       f"{name.strip() or 'شكل ملفاتي'}.toml", mime="text/plain", width="stretch")
    if trial:
        _trial(member, fname, sname, text, up_ref)
    return text, up_zip, up_ref


def _trial(member: bytes, fname: str, sname: str, text: str, up_ref):
    """الشيت النموذج لوحده ← سطوره في الجدول + مشاكله — قبل ما تجمع كل الملفات."""
    tmp = Path(tempfile.mkdtemp(prefix="trial_"))
    try:
        (tmp / "data").mkdir()
        (tmp / "data" / Path(fname).name).write_bytes(member)
        ref = None
        if up_ref is not None:
            ref = tmp / "ref.xlsx"
            ref.write_bytes(up_ref.getvalue())
        res = merge_folder(tmp / "data", ref, text)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    items = res.items[res.items["مكان الملف"].str.contains(f"› {re.escape(sname)} \\(", regex=True)]
    issues = res.issues[res.issues["المكان"].str.contains(f"› {re.escape(sname)}", regex=True)]
    skipped = issues[issues["النوع"] == "اتخطّى"]
    if len(skipped):
        st.error(f"الشيت النموذج نفسه اتخطّى: {skipped.iloc[0]['التفاصيل']}")
        return
    st.success(f"الشيت النموذج اتحوّل لـ {len(items)} سطر.")
    show = items.drop(columns=["id"])
    dates = {c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in show.columns
             if pd.api.types.is_datetime64_any_dtype(show[c])}
    st.dataframe(show, hide_index=True, height=min(400, 38 * len(items) + 40), column_config=dates)
    if len(issues):
        st.caption("اللي الأداة صلّحته أو محتاج مراجعة في الشيت ده:")
        st.dataframe(issues[issues.columns[::-1]], hide_index=True)
