"""قراءة شيت مستخلص واحد.

مفيش أي مكان ثابت: الأداة بتدوّر على الكلمات نفسها.
  1. الرأس: كل خانة ليها عنوان («أسم المشروع :»، «رقم المستخلص :»…) والقيمة أول خلية مليانة
     على يمينه في نفس الصف — فلو الشيت اتزق صف أو عمود، القراءة مش بتبوظ.
  2. جدول البنود: صف العناوين هو اللي فيه «بيان الأعمال»، وكل عمود بيتعرف من عنوانه
     (والكميات/نسبة الإنجاز/الإجمالي ليهم صف تاني تحتهم: سابقة / حالية / إجمالية).
  3. البنود: الأقسام (تعاقدية / إضافية / خصومات) بتتعرف من عناوينها، وسطر عنوان من غير أرقام
     جوّه القسم = «العنصر — النطاق»، وسطور «إجمالى…» بتتخطّى، والجدول بيخلص عند
     «إجمالى أعمال المستخلص». بعدها الذيل: نسبة ضريبة الخصم وملاحظات الضرائب.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from . import clean, schema
from .text import clean_text, matches, normalize, score, starts_like

MAX_COLS = 30
HEADER_SCAN_ROWS = 25


@dataclass
class SheetResult:
    header: dict = field(default_factory=dict)
    items: list = field(default_factory=list)
    fixes: list = field(default_factory=list)       # [(الخانة، الإصلاح)]
    skip_reason: str | None = None
    wht_rate: float | None = None
    tax_note: str | None = None


def _grid(ws) -> list[list]:
    rows = []
    for row in ws.iter_rows(max_col=MAX_COLS, values_only=True):
        rows.append(list(row) + [None] * (MAX_COLS - len(row)))
    return rows


def _is_text(v) -> bool:
    return isinstance(v, str) and v.strip() != ""


def _best_label(text, table: dict):
    """أقرب خانة لنص العنوان ده (score ≥ الحد)، أو None."""
    best, best_score = None, 0.0
    for key, words in table.items():
        s = max(score(text, w) for w in words)
        if s > best_score:
            best, best_score = key, s
    return best if best_score >= 85 else None


def _value_right_of(row: list, col: int, max_gap: int = 8):
    for j in range(col + 1, min(col + 1 + max_gap, len(row))):
        v = row[j]
        if v is None or (isinstance(v, str) and not v.strip()):
            continue
        if _is_text(v) and _best_label(v, schema.HEADER_FIELDS):
            return None             # خلية العنوان اللي بعده — يعني الخانة دي فاضية
        return v
    return None


def _read_header(grid, last_row: int, res: SheetResult) -> dict:
    raw = {}
    for r in range(min(last_row, len(grid))):
        row = grid[r]
        for c, v in enumerate(row):
            if not _is_text(v):
                continue
            key = _best_label(v, schema.HEADER_FIELDS)
            if key and key not in raw:
                raw[key] = _value_right_of(row, c)
    h = {}
    for key in ("project", "contractor", "activity"):
        h[key] = clean_text(raw.get(key))
    h["contract_no"] = clean_text(raw.get("contract_no"))
    if isinstance(raw.get("contract_no"), float) and raw["contract_no"].is_integer():
        h["contract_no"] = str(int(raw["contract_no"]))
    for key, fn in (("contract_value", clean.to_number), ("advance", clean.to_number), ("duration", clean.to_number),
                    ("number", clean.to_int), ("contractor_code", clean.to_int), ("account_no", clean.to_int),
                    ("date", clean.to_date), ("contract_date", clean.to_date)):
        val, fix = fn(raw.get(key))
        h[key] = val
        if fix:
            res.fixes.append((key, fix))
    h["has_national_id"] = raw.get("national_id") is not None
    return h


def _find_table(grid):
    """(صف العناوين، {عمود: رقم}, صف أول بند) أو None."""
    for r, row in enumerate(grid[:60]):
        if not any(_is_text(v) and matches(v, *schema.TABLE_ANCHOR) for v in row):
            continue
        cols, triples = {}, {}
        for c, v in enumerate(row):
            if not _is_text(v):
                continue
            key = _best_label(v, schema.TABLE_COLUMNS)
            if key and key not in cols:
                cols[key] = c
                continue
            tkey = _best_label(v, schema.TRIPLES)
            if tkey and tkey not in triples:
                triples[tkey] = c
        sub = grid[r + 1] if r + 1 < len(grid) else []
        for tkey, c in triples.items():
            for j in range(c, min(c + 4, len(sub))):
                if _is_text(sub[j]):
                    part = _best_label(sub[j], schema.SUBHEADS)
                    if part and f"{tkey}_{part}" not in cols:
                        cols[f"{tkey}_{part}"] = j
        first = r + (2 if triples else 1)
        return r, cols, first
    return None


def _cell(row, cols, key):
    c = cols.get(key)
    return row[c] if c is not None and c < len(row) else None


def _first_text(row, upto: int = 4):
    for v in row[:upto]:
        if _is_text(v):
            return v
    return None


def _numbers_in(row, cols) -> bool:
    for key in ("contract_qty", "rate", "qty_prev", "qty_curr", "qty_total", "amount_curr", "amount_total"):
        v = _cell(row, cols, key)
        if v is not None and clean.to_number(v)[0] is not None:
            return True
    return False


def _split_group(text: str):
    """«بحيرة رقم (1) — غرفة المعدات» → (بحيرة رقم (1)، غرفة المعدات)."""
    t = clean_text(text) or ""
    for sep in (" — ", " – ", " / ", " - "):
        if sep in t:
            a, b = t.split(sep, 1)
            return clean_text(a), clean_text(b)
    return t, t


def _read_footer(grid, start: int, res: SheetResult):
    for r in range(start, min(start + 25, len(grid))):
        row = grid[r]
        for c, v in enumerate(row):
            if not _is_text(v):
                continue
            if matches(v, *schema.WHT_LABEL):
                n, fix = clean.to_number(_value_right_of(row, c))
                if n is not None:
                    res.wht_rate = n / 100 if n > 1 else n
            elif matches(v, *schema.TAX_NOTE_LABEL):
                res.tax_note = clean_text(_value_right_of(row, c))


_NUMERIC_ITEM_FIELDS = ("contract_qty", "rate", "contract_total", "qty_prev", "qty_curr", "qty_total",
                        "progress_prev", "progress_curr", "progress_total",
                        "amount_prev", "amount_curr", "amount_total")


def read_sheet(ws) -> SheetResult:
    res = SheetResult()
    grid = _grid(ws)
    if not any(v is not None for row in grid for v in row):
        res.skip_reason = "شيت فاضي"
        return res
    table = _find_table(grid)
    head_rows = table[0] if table else HEADER_SCAN_ROWS
    res.header = _read_header(grid, head_rows, res)
    missing = [k for k in schema.REQUIRED_HEADER if res.header.get(k) in (None, "")]
    if missing or not table:
        res.skip_reason = "مش شيت مستخلص (مفيهوش " + ("جدول بنود" if not table else "، ".join(missing)) + ")"
        return res

    _, cols, first = table
    section, element, scope = None, None, None
    footer_at = len(grid)
    for r in range(first, len(grid)):
        row = grid[r]
        if not any(v is not None and not (isinstance(v, str) and not v.strip()) for v in row):
            continue
        lead = _first_text(row)
        if lead is not None and any(matches(v, *schema.FOOTER_MARKERS) for v in row if _is_text(v)):
            footer_at = r
            break
        has_numbers = _numbers_in(row, cols)
        if lead is not None and not has_numbers:
            sec = next((k for k, words in schema.SECTION_WORDS.items()
                        if any(starts_like(lead, w) for w in words)), None)
            if sec:
                section, element, scope = sec, None, None
                continue
        if lead is not None and any(starts_like(lead, p) for p in schema.SUBTOTAL_PREFIX) \
                and _cell(row, cols, "description") in (None, ""):
            continue                                    # إجمالى القسم
        desc = clean_text(_cell(row, cols, "description"))
        if not has_numbers and desc is None:
            if lead is not None:
                element, scope = _split_group(lead)     # عنوان عنصر — نطاق
            continue
        item = {"section": section or 1, "element": element, "scope": scope, "description": desc,
                "unit": clean_text(_cell(row, cols, "unit")), "notes": clean_text(_cell(row, cols, "notes")),
                "excel_row": r + 1}
        if section is None:
            res.fixes.append(("section", "بند قبل أي قسم — اتحسب «أعمال تعاقدية»"))
        for key in _NUMERIC_ITEM_FIELDS:
            n, fix = clean.to_number(_cell(row, cols, key))
            item[key] = n
            if fix:
                res.fixes.append((key, fix))
        res.items.append(item)
    _read_footer(grid, footer_at, res)
    if not res.items:
        res.skip_reason = "مستخلص من غير بنود"
    return res
