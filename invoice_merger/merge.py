"""الدمج: فولدرات ← ملفات ← شيتات ← جدول واحد، حسب ملف الإعدادات.

merge_folder(root, reference_file, profile) بيرجّع MergeResult:
  items   DataFrame: للمستخلصات نفس الـ 41 عمود بتوع «جدول مقاولات الباطن» (schema.COLUMNS)،
          ولأي شكل تاني الأعمدة اللي ملف الإعدادات سمّاها (Profile.output_columns)
  issues  DataFrame: كل اللي اتخطّى أو اتصلّح أو محتاج مراجعة، ومكانه بالظبط
  stats   أرقام سريعة (فولدرات، ملفات، شيتات، بنود)
"""
from __future__ import annotations

import collections
import re
import warnings
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd

from . import schema
from .profile import Profile, load
from .sheet import read_sheet
from .text import best_match, clean_text, matches, normalize

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

_PROJECT_CODE = re.compile(r"^\s*(\d{2})\s*[-–]\s*(\d{2})")
ISSUE_COLUMNS = ["النوع", "المكان", "التفاصيل"]
SKIPPED, FIXED, CHECK = "اتخطّى", "اتصلّح", "محتاج مراجعة"


@dataclass
class MergeResult:
    items: pd.DataFrame
    issues: pd.DataFrame
    stats: dict = field(default_factory=dict)


# ── الملفات المرجعية ─────────────────────────────────────────────────────
def _sheet_like(wb, *names):
    for ws in wb.worksheets:
        if matches(ws.title, *names):
            return ws
    return None


def _table(ws) -> pd.DataFrame:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows[1:], columns=[clean_text(c) or f"col{i}" for i, c in enumerate(rows[0])])


def _pairs(df: pd.DataFrame, key_labels, name_labels) -> dict:
    """{الكود: الاسم} من جدول مرجعي — الأعمدة بتتعرف بعناوينها (تقريبياً)."""
    if df.empty:
        return {}
    key_col = next((c for c in df.columns if matches(c, *key_labels)), df.columns[0])
    name_col = next((c for c in df.columns if matches(c, *name_labels)),
                    df.columns[1] if len(df.columns) > 1 else df.columns[0])
    out = {}
    for code, name in zip(df[key_col], df[name_col]):
        if pd.notna(code) and pd.notna(name):
            try:
                code = int(code)
            except (TypeError, ValueError):
                code = clean_text(code)
            out[code] = clean_text(name)
    return out


def load_reference(path, sheet=("المقاولين", "المقاول"), key=("كود المقاول",), name=("اسم المقاول",)):
    """{كود: اسم} من شيت في ملف مرجعي، + {كود النشاط: اسمه} لو فيه شيت «النشاط» (للمستخلصات)."""
    if not path:
        return {}, {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = _sheet_like(wb, *sheet)
        main = _pairs(_table(ws), key, name) if ws is not None else {}
        ws = _sheet_like(wb, "النشاط", "الأنشطة")
        activities = _pairs(_table(ws), ("id", "كود النشاط"), ("النشاط",)) if ws is not None else {}
        return main, activities
    finally:
        wb.close()


# ── مساعدات ──────────────────────────────────────────────────────────────
def _project_code(project_name, folder_name):
    for text in (project_name, folder_name):
        m = _PROJECT_CODE.match(str(text or ""))
        if m:
            return int(m.group(1) + m.group(2))
    return None


_UNIT_BY_NAME = {normalize(v): k for k, v in schema.UNITS.items()}
_UNIT_BY_NAME.update({normalize(k): v for k, v in schema.UNIT_ALIASES.items()})


def _unit(text):
    if not text:
        return None, None
    n = normalize(text.translate(str.maketrans("٢٣", "23")))
    code = _UNIT_BY_NAME.get(n)
    if code is None:
        code, _ = best_match(text, schema.UNITS)
    return (code, schema.UNITS[code]) if code else (None, text)


def _round(v, nd=3):
    return None if v is None else round(v, nd)


class _Issues:
    def __init__(self):
        self.rows = []

    def add(self, kind, place, details):
        self.rows.append({"النوع": kind, "المكان": place, "التفاصيل": details})

    def frame(self):
        return pd.DataFrame(self.rows, columns=ISSUE_COLUMNS)


# ── الدمج ────────────────────────────────────────────────────────────────
def iter_workbooks(root: Path):
    """(الفولدر، الملف) — الملفات المؤقتة (~$) بتتخطّى."""
    for path in sorted(root.rglob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        yield path.parent, path


def merge_folder(root, reference_file=None, profile=None, progress=None) -> MergeResult:
    root = Path(root)
    p: Profile = load(profile)
    if p.postprocess == "certificates":
        reference, activities = load_reference(reference_file)
        columns = schema.COLUMNS
    else:
        reference, activities = ({}, {})
        if p.link and reference_file:
            reference, _ = load_reference(reference_file, p.link["sheet"], p.link["key_column"], p.link["name_column"])
        columns = p.output_columns()
    issues, records = _Issues(), []
    names = _field_names(p)
    seen_docs = {}
    stats = collections.Counter()
    folders = set()
    files = list(iter_workbooks(root))
    for i, (folder, path) in enumerate(files, 1):
        rel = path.relative_to(root).as_posix()
        if progress:
            progress(i, len(files), rel)
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception as e:      # noqa: BLE001 — ملف بايظ مايوقفش الباقي
            issues.add(SKIPPED, rel, f"الملف مش بيتفتح: {e}")
            stats["files_failed"] += 1
            continue
        stats["files"] += 1
        try:
            for ws in wb.worksheets:
                place = f"{rel} › {ws.title}"
                res = read_sheet(ws, p)
                if res.skip_reason:
                    issues.add(SKIPPED, place, res.skip_reason)
                    stats["sheets_skipped"] += 1
                    continue
                stats["sheets"] += 1
                for kind, n in collections.Counter(f for _, f in res.fixes).items():
                    issues.add(FIXED, place, f"{kind} × {n}")
                for key, problem, row in res.problems:
                    issues.add(CHECK, f"{place} (صف {row})" if row else place, f"«{names.get(key, key)}»: {problem}")
                _run_checks(res, p, place, seen_docs, issues)
                if p.postprocess == "certificates":
                    records.extend(_certificate_rows(res, folder, place, reference, activities, issues, folders))
                else:
                    records.extend(_generic_rows(res, p, folder, root, place, reference, issues, folders))
        finally:
            wb.close()
    items = pd.DataFrame(records, columns=columns)
    items["id"] = range(1, len(items) + 1)
    if p.postprocess != "certificates":            # أرقام صحيحة تفضل صحيحة حتى لو فيه خانات فاضية (5017 مش 5017.0)
        ints = [f.column for f in list(p.header.values()) + list(p.columns.values()) + list(p.footer.values())
                if f.type == "int" and f.column in items.columns]
        for c in ints:
            items[c] = pd.to_numeric(items[c], errors="coerce").astype("Int64")
    stats = dict(stats, projects=len(folders), items=len(items), profile=p.name, kind=p.postprocess or "generic")
    if p.postprocess == "certificates":
        stats["contractors"] = int(items["كود المقاول"].nunique()) if len(items) else 0
    return MergeResult(items=items, issues=issues.frame(), stats=stats)


# ── الفحوصات ([checks] في ملف الإعدادات) ─────────────────────────────────
def _field_names(p: Profile) -> dict:
    """{مفتاح الخانة: الاسم اللي المستخدم يفهمه} — لتقرير المشاكل."""
    out = {}
    for fields in (p.header, p.columns, p.footer):
        out.update({k: f.column or f.labels[0] for k, f in fields.items()})
    for k, t in p.triples.items():
        out.update({f"{k}_{part}": t.columns.get(part) or f"{t.labels[0]} ({part})" for part in t.parts})
    return out


def _run_checks(res, p: Profile, place, seen_docs, issues):
    doc_key = p.checks.get("doc_no")
    if doc_key:
        no = res.header.get(doc_key)
        if no not in (None, ""):
            if no in seen_docs:
                issues.add(CHECK, place, f"رقم المستند «{no}» متكرر — موجود كمان في «{seen_docs[no]}»")
            else:
                seen_docs[no] = place
    total_key, line_key = p.checks.get("total"), p.checks.get("line_total")
    if total_key and line_key and res.items:
        def value(k):
            return res.header.get(k) if k in p.header else res.footer.get(k)
        written = value(total_key)
        values = [it.get(line_key) for it in res.items if it.get(line_key) is not None]
        values += [v for v in map(value, p.checks.get("plus", ())) if v is not None]     # زي الضريبة
        if written is not None and values:
            got = sum(values)
            whole = float(written).is_integer()          # إجمالي مكتوب من غير قروش ← البنود متقرّبة هي كمان
            allowed = 0.5 * (len(values) + 1) if whole else 0.05 + 0.01 * len(values)   # فرق التقريب بس
            if abs(got - written) > allowed:
                issues.add(CHECK, place, f"الإجمالي المكتوب {written:,.2f} مش بيساوي مجموع البنود{' + الضريبة' if p.checks.get('plus') else ''} {got:,.2f} "
                                         f"(الفرق {written - got:,.2f})")


# ── أي شكل: الأعمدة اللي ملف الإعدادات سمّاها ────────────────────────────
def _generic_rows(res, p: Profile, folder, root, place, reference, issues, folders):
    rel_folder = folder.relative_to(root).as_posix() if folder != root else ""
    folders.add(rel_folder)
    base = {f.column: res.header.get(k) for k, f in p.header.items() if f.column}
    if p.folder_column:
        base[p.folder_column] = rel_folder or None
    if p.link and p.link.get("column"):
        base[p.link["column"]] = _linked_name(res.header, p, reference, place, issues)
    base.update({f.column: res.footer.get(k) for k, f in p.footer.items() if f.column})
    names = {code: name for code, name, _ in p.sections}
    out = []
    for it in res.items:
        row = dict(base)
        if p.section_columns:
            code_col, name_col = p.section_columns
            if code_col:
                row[code_col] = it["section"]
            if name_col:
                row[name_col] = names.get(it["section"])
        if p.groups:
            a, b = it["group"]
            cols = p.groups["columns"]
            row[cols[0]] = a or p.groups["default"]
            if len(cols) > 1:
                row[cols[1]] = b or p.groups["default"]
        row.update({f.column: it.get(k) for k, f in p.columns.items() if f.column})
        for k, t in p.triples.items():
            row.update({col: it.get(f"{k}_{part}") for part, col in t.columns.items()})
        row["مكان الملف"] = f"{place} (صف {it['excel_row']})"
        out.append(row)
    return out


def _linked_name(header, p: Profile, reference, place, issues):
    if not reference:
        return None
    key = header.get(p.link["key"])
    if key is None and p.link.get("by_name") and header.get(p.link["by_name"]):
        key, _score = best_match(header[p.link["by_name"]], reference)
        if key is not None:
            issues.add(FIXED, place, f"الكود مش مكتوب — اتجاب من الاسم «{header[p.link['by_name']]}» ({key})")
    if key is None:
        issues.add(CHECK, place, "مفيش كود للربط بالملف المرجعي")
        return None
    if key not in reference:
        issues.add(CHECK, place, f"الكود {key} مش موجود في الملف المرجعي")
        return None
    return reference[key]


# ── المستخلصات: الـ 41 عمود + الحسابات الخاصة بيها ───────────────────────
def _contractor(h, contractors, place, issues):
    code, name = h.get("contractor_code"), h.get("contractor")
    if code is None and name and contractors:
        code, _score = best_match(name, contractors)
        if code is not None:
            issues.add(FIXED, place, f"كود المقاول مش مكتوب — اتجاب من الاسم «{name}» ({code})")
    if code is None:
        issues.add(CHECK, place, f"مقاول من غير كود: «{name}»")
        return None, name
    if contractors and code not in contractors:
        issues.add(CHECK, place, f"كود المقاول {code} مش موجود في ملف المقاولين")
        return code, f"{code}-{name}" if name else str(code)
    return code, f"{code}-{contractors.get(code, name)}"


def _certificate_rows(res, folder, place, contractors, activities, issues, projects):
    h = res.header
    project_code = _project_code(h.get("project"), folder.name)
    if project_code is None:
        issues.add(CHECK, place, "كود المشروع مش واضح من اسم المشروع ولا اسم الفولدر")
    projects.add(project_code or h.get("project"))
    contractor_code, contractor_name = _contractor(h, contractors, place, issues)
    activity_code = None
    if h.get("activity") and activities:
        activity_code, _ = best_match(h["activity"], activities)
        if activity_code is None:
            issues.add(CHECK, place, f"النشاط «{h['activity']}» مش موجود في قائمة الأنشطة")
    wht = res.footer.get("wht_rate")
    tax_note = res.footer.get("tax_note")
    no_vat = bool(tax_note) and matches(tax_note, *schema.NO_VAT)
    out = []
    for it in res.items:
        unit_code, unit = _unit(it["unit"])
        contract_total = it["contract_total"]
        if contract_total is None and it["contract_qty"] is not None and it["rate"] is not None:
            contract_total = it["contract_qty"] * it["rate"]
        net_qty = (it["contract_qty"] * it["progress_total"]
                   if it["contract_qty"] is not None and it["progress_total"] is not None else None)
        current = it["amount_curr"]
        net_after_wht = current * (1 - wht) if current is not None and wht is not None else None
        incl_vat = None
        if net_after_wht is not None:
            incl_vat = net_after_wht if no_vat else net_after_wht + current * schema.VAT_RATE
        section = it["section"] or 1
        element, scope = it["group"]
        out.append([
            None, project_code, h.get("project"), contractor_code, contractor_name, h.get("date"),
            h.get("number"), activity_code, h.get("activity"), section, schema.SECTIONS[section],
            element or schema.DEFAULT_SCOPE, scope or schema.DEFAULT_SCOPE, it["description"],
            unit_code, unit, it["rate"], it["contract_qty"], _round(net_qty),
            it["qty_prev"], it["qty_curr"], it["qty_total"],
            it["progress_prev"], it["progress_curr"], it["progress_total"],
            it["amount_prev"], current, it["amount_total"],
            _round(net_after_wht), wht, _round(incl_vat), tax_note,
            h.get("contract_value"), _round(contract_total), h.get("contract_no"), h.get("contract_date"),
            h.get("duration"), h.get("advance"), it["notes"], f"{place} (صف {it['excel_row']})", 0,
        ])
    return out


# ── الحفظ ────────────────────────────────────────────────────────────────
def write_excel(items: pd.DataFrame, path, sheet_name: str = "البنود") -> None:
    """شيت واحد: من اليمين للشمال، العناوين ثابتة فوق، والتواريخ بتنسيق يوم/شهر/سنة."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        items.to_excel(xw, sheet_name=sheet_name, index=False)
        ws = xw.sheets[sheet_name]
        ws.sheet_view.rightToLeft = True
        ws.freeze_panes = "B2"
        fill, font = PatternFill("solid", fgColor="1F3A5F"), Font(bold=True, color="FFFFFF")
        for c, name in enumerate(items.columns, 1):
            cell = ws.cell(1, c)
            cell.fill, cell.font = fill, font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            width = 60 if name == "بيان الاعمال" else 45 if name == "مكان الملف" else max(10, min(28, len(str(name)) + 4))
            ws.column_dimensions[get_column_letter(c)].width = width
            if str(name).startswith("تاريخ") or str(name) == "التاريخ":
                for row in ws.iter_rows(min_row=2, min_col=c, max_col=c):
                    row[0].number_format = "dd/mm/yyyy"
        ws.row_dimensions[1].height = 32
        ws.auto_filter.ref = ws.dimensions
