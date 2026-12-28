"""قراءة شيت واحد حسب ملف الإعدادات (profile.py).

مفيش أي مكان ثابت ولا كلمة مكتوبة هنا — كله من ملف الإعدادات:
  1. الرأس: كل خانة ليها كلمات («أسم المشروع :»، «رقم الفاتورة»…) والقيمة بتتدوّر عليها:
     في نفس الخانة («رقم الأمر: 5012»)، أو أول خلية مليانة على يمينها، أو الخلية اللي تحتها
     (صف كلمات وتحته صف قيم) — فلو الشيت اتزق صف أو عمود، القراءة مش بتبوظ. ولو الكلمة
     مالقيناهاش خالص والخانة ليها مكان في النموذج (cell)، بنقرا المكان ده.
  2. الجدول: صف العناوين هو اللي فيه كلمة anchor، وكل عمود بيتعرف من عنوانه
     (والأعمدة الثلاثية ليها صف تاني تحتها: سابقة / حالية / إجمالية مثلاً).
  3. البنود: الأقسام بتتعرف من عناوينها، وسطر عنوان من غير بيانات جوّه القسم = مجموعة
     (زي «العنصر — النطاق»)، وسطور skip (زي «إجمالى…») بتتخطّى، والجدول بيخلص عند end.
     بعدها الذيل: خانات footer.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from . import clean
from .profile import Profile
from .text import clean_text, matches, score, starts_like

MAX_COLS = 30
HEADER_SCAN_ROWS = 25

_CONVERT = {"number": clean.to_number, "int": clean.to_int, "date": clean.to_date, "percent": clean.to_number}


@dataclass
class SheetResult:
    header: dict = field(default_factory=dict)
    items: list = field(default_factory=list)
    footer: dict = field(default_factory=dict)
    fixes: list = field(default_factory=list)       # [(الخانة، الإصلاح)]
    problems: list = field(default_factory=list)    # [(الخانة، المشكلة، رقم الصف)] — قيم مااتفهمتش
    skip_reason: str | None = None


def _grid(ws) -> list[list]:
    rows = []
    for row in ws.iter_rows(max_col=MAX_COLS, values_only=True):
        rows.append(list(row) + [None] * (MAX_COLS - len(row)))
    return rows


def _is_text(v) -> bool:
    return isinstance(v, str) and v.strip() != ""


def _empty(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def _best_label(text, table: dict):
    """أقرب خانة لنص العنوان ده (score ≥ الحد)، أو None. table = {مفتاح: (كلمات)}."""
    best, best_score = None, 0.0
    for key, words in table.items():
        s = max(score(text, w) for w in words)
        if s > best_score:
            best, best_score = key, s
    return best if best_score >= 85 else None


def _value_right_of(row: list, col: int, labels: dict, max_gap: int = 8):
    for j in range(col + 1, min(col + 1 + max_gap, len(row))):
        v = row[j]
        if _empty(v):
            continue
        if _is_text(v) and _best_label(v, labels):
            return None             # خلية العنوان اللي بعده — يعني الخانة دي فاضية
        return v
    return None


def _split_inline(text, labels: dict):
    """«رقم الأمر: 5012» ← (المفتاح، "5012") لو الكلمة والقيمة في نفس الخانة، وإلا (None، None)."""
    for sep in (":", "："):
        if sep in text:
            left, right = text.split(sep, 1)
            if right.strip():
                key = _best_label(left, labels)
                if key:
                    return key, right.strip()
    return None, None


def _is_label(v, labels: dict) -> bool:
    return _is_text(v) and (_best_label(v, labels) is not None or _split_inline(v, labels)[0] is not None)


def _value_below(grid, r: int, c: int, labels: dict, stop: int):
    if r + 1 >= min(stop, len(grid)):
        return None
    v = grid[r + 1][c]
    return None if _empty(v) or _is_label(v, labels) else v


def _cell(grid, address: str):
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    col, row = coordinate_from_string(address)
    r, c = row - 1, column_index_from_string(col) - 1
    return grid[r][c] if r < len(grid) and c < len(grid[r]) else None


def _convert(value, kind, key, res: SheetResult, row: int | None = None):
    if kind == "text":
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        return clean_text(value)
    val, fix = _CONVERT[kind](value)
    if fix and val is None:
        res.problems.append((key, fix, row))      # مش إصلاح: القيمة مااتفهمتش ومحتاجة مراجعة
    elif fix:
        res.fixes.append((key, fix))
    if kind == "percent" and val is not None and val > 1:
        val /= 100
    return val


def _find_fields(grid, rows: range, fields: dict) -> dict:
    """{مفتاح: القيمة الخام} للخانات اللي كلمتها اتلقت (حتى لو قيمتها فاضية)."""
    labels = {k: f.labels for k, f in fields.items()}
    raw = {}
    for r in rows:
        if r >= len(grid):
            break
        row = grid[r]
        for c, v in enumerate(row):
            if not _is_text(v):
                continue
            key, val = _split_inline(v, labels)
            if key is None:
                key = _best_label(v, labels)
                if key is None or key in raw:
                    continue
                val = _value_right_of(row, c, labels)
                if val is None:
                    val = _value_below(grid, r, c, labels, rows.stop)
            if key not in raw:
                raw[key] = val
    return raw


def _read_fields(grid, rows: range, fields: dict, res: SheetResult) -> dict:
    raw = _find_fields(grid, rows, fields)
    return {k: _convert(raw.get(k), f.type, k, res) for k, f in fields.items()}


def _find_table(grid, p: Profile):
    """(صف العناوين، {مفتاح: رقم العمود}, صف أول بند) أو None."""
    col_labels = {k: f.labels for k, f in p.columns.items()}
    tri_labels = {k: t.labels for k, t in p.triples.items()}
    need = max(2, min(3, len(col_labels)))
    for r, row in enumerate(grid[:60]):
        anchored = any(_is_text(v) and matches(v, *p.anchor) for v in row)
        if not anchored:
            # صف العناوين ممكن يتعرف كمان من عناوين أعمدة كفاية (لو كلمة anchor نفسها اتكتبت بشكل تاني)
            hits = sum(1 for v in row if _is_text(v) and _best_label(v, col_labels))
            if hits < need:
                continue
        cols, triples = {}, {}
        for c, v in enumerate(row):
            if not _is_text(v):
                continue
            key = _best_label(v, col_labels)
            if key and key not in cols:
                cols[key] = c
                continue
            tkey = _best_label(v, tri_labels)
            if tkey and tkey not in triples:
                triples[tkey] = c
        sub = grid[r + 1] if r + 1 < len(grid) else []
        for tkey, c in triples.items():
            parts = p.triples[tkey].parts
            for j in range(c, min(c + len(parts) + 1, len(sub))):
                if _is_text(sub[j]):
                    part = _best_label(sub[j], parts)
                    if part and f"{tkey}_{part}" not in cols:
                        cols[f"{tkey}_{part}"] = j
        return r, cols, r + (2 if triples else 1)
    return None


def _first_text(row, upto: int = 4):
    for v in row[:upto]:
        if _is_text(v):
            return v
    return None


def _split_group(text: str, seps):
    t = clean_text(text) or ""
    for sep in seps:
        if sep in t:
            a, b = t.split(sep, 1)
            return clean_text(a), clean_text(b)
    return t, t


def _item_fields(p: Profile) -> dict:
    """{مفتاح البند: النوع} — أعمدة الجدول + كل جزء من الأعمدة الثلاثية."""
    out = {k: f.type for k, f in p.columns.items()}
    for k, t in p.triples.items():
        for part in t.parts:
            out[f"{k}_{part}"] = t.type
    return out


def read_sheet(ws, p: Profile) -> SheetResult:
    res = SheetResult()
    grid = _grid(ws)
    if not any(not _empty(v) for row in grid for v in row):
        res.skip_reason = "شيت فاضي"
        return res
    table = _find_table(grid, p)
    head_rows = table[0] if table else HEADER_SCAN_ROWS
    raw = _find_fields(grid, range(head_rows), p.header)
    if table and any(k in raw for k in p.required):       # الشيت اتعرف بالكلمات ← الناقص من مكانه في النموذج
        labels = {k: f.labels for k, f in p.header.items()}
        for k, f in p.header.items():
            if k not in raw and f.cell:
                v = _cell(grid, f.cell)
                if not _empty(v) and not _is_label(v, labels):
                    raw[k] = v
                    res.fixes.append((k, "اتقرت من مكانها في النموذج"))
    res.header = {k: _convert(raw.get(k), f.type, k, res) for k, f in p.header.items()}
    missing = [p.header[k].labels[0] for k in p.required if res.header.get(k) in (None, "")]
    if missing or not table:
        res.skip_reason = f"مش شيت «{p.name}» (مفيهوش " + ("جدول بنود" if not table else "، ".join(missing)) + ")"
        return res

    _, cols, first = table
    kinds = _item_fields(p)
    text_keys = [k for k, t in kinds.items() if t == "text" and k in cols]
    num_keys = [k for k, t in kinds.items() if t != "text" and k in cols]
    section_words = {code: words for code, _name, words in p.sections}
    section, group = None, (None, None)
    footer_at = len(grid)
    for r in range(first, len(grid)):
        row = grid[r]
        if all(_empty(v) for v in row):
            continue
        if p.end and any(_is_text(v) and matches(v, *p.end) for v in row):
            footer_at = r
            break
        lead = _first_text(row)
        texts = {k: clean_text(row[cols[k]]) for k in text_keys if _is_text(row[cols[k]])}
        has_numbers = any(not _empty(row[cols[k]]) and clean.to_number(row[cols[k]])[0] is not None for k in num_keys)
        lead_is_data = lead is not None and clean_text(lead) in texts.values()
        if lead is not None and not has_numbers and section_words:
            sec = next((c for c, words in section_words.items() if any(starts_like(lead, w) for w in words)), None)
            if sec:
                section, group = sec, (None, None)
                continue
        if lead is not None and not lead_is_data and p.skip and any(starts_like(lead, w) for w in p.skip):
            continue                                    # سطر إجمالي
        if not has_numbers and not texts:
            if lead is not None and p.groups:
                group = _split_group(lead, p.groups["split"])
            continue
        item = {"excel_row": r + 1, "section": section, "group": group}
        if p.sections and section is None:
            item["section"] = p.default_section
            res.fixes.append(("section", f"بند قبل أي قسم — اتحسب «{dict((c, n) for c, n, _ in p.sections)[p.default_section]}»"))
        for key, kind in kinds.items():
            item[key] = _convert(row[cols[key]] if key in cols else None, kind, key, res, r + 1)
        res.items.append(item)
    res.footer = _read_fields(grid, range(footer_at, min(footer_at + 25, len(grid))), p.footer, res)
    if not res.items:
        res.skip_reason = "شيت من غير بنود"
    return res
