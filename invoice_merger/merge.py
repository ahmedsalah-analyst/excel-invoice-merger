"""الدمج: فولدر لكل مشروع ← ملف لكل مقاول ← شيت لكل مستخلص ← جدول واحد.

merge_folder(root, contractors_file) بيرجّع MergeResult:
  items   DataFrame بنفس الـ 41 عمود بتوع «جدول مقاولات الباطن» (schema.COLUMNS)
  issues  DataFrame: كل اللي اتخطّى أو اتصلّح أو محتاج مراجعة، ومكانه بالظبط
  stats   أرقام سريعة (مشاريع، ملفات، شيتات، بنود)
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


def load_reference(path) -> tuple[dict, dict]:
    """({كود المقاول: الاسم}, {كود النشاط: الاسم}) من ملف المقاولين (شيت «المقاولين» + «النشاط» لو موجود)."""
    if not path:
        return {}, {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        contractors, activities = {}, {}
        ws = _sheet_like(wb, "المقاولين", "المقاول")
        if ws is not None:
            df = _table(ws)
            code_col = next((c for c in df.columns if matches(c, "كود المقاول")), df.columns[0])
            name_col = next((c for c in df.columns if matches(c, "اسم المقاول")), df.columns[1])
            for code, name in zip(df[code_col], df[name_col]):
                if pd.notna(code) and pd.notna(name):
                    contractors[int(code)] = clean_text(name)
        ws = _sheet_like(wb, "النشاط", "الأنشطة")
        if ws is not None:
            df = _table(ws)
            for code, name in zip(df.iloc[:, 0], df.iloc[:, 1]):
                if pd.notna(code) and pd.notna(name):
                    activities[int(code)] = clean_text(name)
        return contractors, activities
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
    """(فولدر المشروع، الملف) — الملفات المؤقتة (~$) بتتخطّى."""
    for path in sorted(root.rglob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        yield path.parent, path


def merge_folder(root, contractors_file=None, progress=None) -> MergeResult:
    root = Path(root)
    contractors, activities = load_reference(contractors_file)
    issues, records = _Issues(), []
    stats = collections.Counter()
    projects = set()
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
                res = read_sheet(ws)
                if res.skip_reason:
                    issues.add(SKIPPED, place, res.skip_reason)
                    stats["sheets_skipped"] += 1
                    continue
                stats["sheets"] += 1
                for kind, n in collections.Counter(f for _, f in res.fixes).items():
                    issues.add(FIXED, place, f"{kind} × {n}")
                records.extend(_rows_for(res, folder, place, contractors, activities, issues, projects))
        finally:
            wb.close()
    items = pd.DataFrame(records, columns=schema.COLUMNS)
    items["id"] = range(1, len(items) + 1)
    stats.update(projects=len(projects), items=len(items),
                 contractors=int(items["كود المقاول"].nunique()) if len(items) else 0)
    return MergeResult(items=items, issues=issues.frame(), stats=dict(stats))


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


def _rows_for(res, folder, place, contractors, activities, issues, projects):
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
    wht = res.wht_rate
    no_vat = bool(res.tax_note) and matches(res.tax_note, *schema.NO_VAT)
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
        section = it["section"]
        out.append([
            None, project_code, h.get("project"), contractor_code, contractor_name, h.get("date"),
            h.get("number"), activity_code, h.get("activity"), section, schema.SECTIONS[section],
            it["element"] or schema.DEFAULT_SCOPE, it["scope"] or schema.DEFAULT_SCOPE, it["description"],
            unit_code, unit, it["rate"], it["contract_qty"], _round(net_qty),
            it["qty_prev"], it["qty_curr"], it["qty_total"],
            it["progress_prev"], it["progress_curr"], it["progress_total"],
            it["amount_prev"], current, it["amount_total"],
            _round(net_after_wht), wht, _round(incl_vat), res.tax_note,
            h.get("contract_value"), _round(contract_total), h.get("contract_no"), h.get("contract_date"),
            h.get("duration"), h.get("advance"), it["notes"], f"{place} (صف {it['excel_row']})", 0,
        ])
    return out


# ── الحفظ ────────────────────────────────────────────────────────────────
def write_excel(items: pd.DataFrame, path, sheet_name: str = "البنود") -> None:
    """شيت واحد بالـ 41 عمود: من اليمين للشمال، العناوين ثابتة فوق، والتواريخ بتنسيق يوم/شهر/سنة."""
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
            width = 60 if name == "بيان الاعمال" else 45 if name == "مكان الملف" else max(10, min(28, len(name) + 4))
            ws.column_dimensions[get_column_letter(c)].width = width
            if name.startswith("تاريخ"):
                for row in ws.iter_rows(min_row=2, min_col=c, max_col=c):
                    row[0].number_format = "dd/mm/yyyy"
        ws.row_dimensions[1].height = 32
        ws.auto_filter.ref = ws.dimensions
