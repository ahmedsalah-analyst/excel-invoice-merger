"""ملف الإعدادات من شيت نموذج: الأداة بتقرا الشيت وتطلّع الخانات والجدول والإجماليات لوحدها،
والمستخدم يعلّم على اللي محتاجه، والأداة تكتب ملف الإعدادات (TOML) من العلامات.

  detect(ws)            ← Draft: كل «كلمة ← قيمة» فوق الجدول وتحته، وأعمدة الجدول، ونوع كل قيمة
  Draft.add_cell(r, c)  ← خانة زيادة المستخدم ضغط عليها بنفسه
  to_toml(draft, name)  ← نص ملف الإعدادات (نفس الشكل اللي profile.load بيقراه)
  restore(draft, spec)  ← العلامات ترجع من ملف إعدادات اتحفظ قبل كده
"""
from __future__ import annotations

import datetime as dt
import json
import re
from dataclasses import dataclass, field

from openpyxl.utils import get_column_letter

from . import clean
from .profile import load
from .sheet import _empty, _grid, _is_text
from .text import clean_text, matches, normalize

MAX_GAP = 8                 # أبعد قيمة على يمين الكلمة (نفس اللي sheet.py بيدوّر فيه)
FOOTER_ROWS = 25
_DOTS = re.compile(r"^[\s.…_\-ـ*]+$")


@dataclass
class Candidate:
    """خانة واحدة الأداة لقتها (أو المستخدم ضغط عليها) — والعلامات اللي المستخدم بيغيّرها."""
    key: str                    # h1 / c1 / f1 — اسم داخلي
    part: str                   # header / column / footer
    label: str                  # الكلمة زي ما هي في الشيت
    value: object               # القيمة في النموذج (أو أول قيمة في العمود)
    cell: str | None            # مكان القيمة («C4») — للرأس بس
    where: str                  # inline / right / below / column / manual
    type: str = "text"
    use: bool = True            # ✔ عايزها في الناتج
    name: str = ""              # اسم العمود في الناتج
    required: bool = False      # لازم تكون موجودة عشان الشيت يتحسب
    extra: list = field(default_factory=list)      # كلمات تانية لنفس الخانة

    @property
    def labels(self) -> list:
        out = []
        for w in [label_text(self.label), *self.extra]:
            w = clean_text(w)
            if w and w not in out:
                out.append(w)
        return out


@dataclass
class Draft:
    sheet: str
    grid: list
    header: list = field(default_factory=list)
    columns: list = field(default_factory=list)
    footer: list = field(default_factory=list)
    table_row: int | None = None        # صف عناوين الجدول (من 0)
    last_row: int | None = None         # آخر صف بنود
    checks: dict = field(default_factory=dict)      # {doc_no, total, plus, line_total} — مفاتيح خانات
    link: dict | None = None            # {sheet, key, key_column, name_column, by_name, column}

    @property
    def all(self) -> list:
        return self.header + self.columns + self.footer

    def get(self, key: str) -> Candidate | None:
        return next((c for c in self.all if c.key == key), None)

    def preview(self, r: int, c: int) -> dict:
        """الخانة دي لو اتضافت: {label, value, part, where, cell} — الكلمة اللي جنبها أو فوقها بتبقى اسمها."""
        v = self.grid[r][c] if r < len(self.grid) and c < len(self.grid[r]) else None
        where, value, cell, label = "manual", v, _addr(r, c), None
        pair = _inline(v)
        if pair:
            label, value, where, cell = pair[0], pair[1], "inline", None
        if label is None:
            label = _label_near(self.grid, r, c) or (label_text(v) if self.table_row == r else "")
        if self.table_row is not None and r == self.table_row:
            part = "column"
        elif self.table_row is not None and self.last_row is not None and r > self.last_row:
            part = "footer"
        else:
            part = "header"
        return {"label": label, "value": value, "part": part, "where": where, "cell": cell, "at": _addr(r, c)}

    def add_cell(self, r: int, c: int, label: str | None = None) -> Candidate:
        """المستخدم ضغط على خانة (صف r وعمود c من 0) وضافها."""
        info = self.preview(r, c)
        part, value, where, cell = info["part"], info["value"], info["where"], info["cell"]
        label = label_text(label) if label else info["label"]
        items = {"header": self.header, "column": self.columns, "footer": self.footer}[part]
        key = _next_key({"header": "h", "column": "c", "footer": "f"}[part], self.all)
        cand = Candidate(key, part, label, value, cell if part == "header" else None, where,
                         guess_type([value], label, part), True, label_text(label))
        items.append(cand)
        return cand


# ── مساعدات ──────────────────────────────────────────────────────────────
def _addr(r: int, c: int) -> str:
    return f"{get_column_letter(c + 1)}{r + 1}"


def label_text(text) -> str:
    """«رقم الأمر :» ← «رقم الأمر»."""
    return (clean_text(str(text or "")) or "").strip(" :：-–—").strip()


def _numeric(v) -> bool:
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    return isinstance(v, str) and clean.to_number(v)[0] is not None


def _is_date(v) -> bool:
    if isinstance(v, (dt.datetime, dt.date)):
        return True
    return isinstance(v, str) and not _numeric(v) and clean.to_date(v)[0] is not None


def _wordy(v) -> bool:
    """نص كلام (مش رقم ولا تاريخ)."""
    return _is_text(v) and not _numeric(v) and not _is_date(v)


def _junk(v) -> bool:
    return _empty(v) or (isinstance(v, str) and bool(_DOTS.match(v)))


def _inline(v):
    """«رقم الأمر: 5012» ← («رقم الأمر»، «5012»)، وإلا None."""
    if not _is_text(v):
        return None
    for sep in (":", "："):
        if sep in v:
            left, right = v.split(sep, 1)
            if label_text(left) and right.strip() and not _junk(right) and len(label_text(left)) <= 40:
                return label_text(left), right.strip()
    return None


def guess_type(values, label: str = "", part: str = "column") -> str:
    vals = [v for v in values if not _empty(v)]
    if not vals:                                    # فاضية في النموذج: الكلمة بتقول
        return "date" if any(w in normalize(label) for w in ("تاريخ", "date")) else "text"
    if all(_is_date(v) for v in vals):
        return "date"
    nums = [clean.to_number(v)[0] if not isinstance(v, (int, float)) else float(v) for v in vals]
    if all(n is not None for n in nums) and not any(isinstance(v, bool) for v in vals):
        has_pct = any(isinstance(v, str) and "%" in v for v in vals)
        pct_word = "%" in label or any(w in normalize(label) for w in ("خصم", "نسبه"))
        if has_pct or (pct_word and all(0 <= n <= 1 for n in nums)):
            return "percent"
        leading_zero = any(isinstance(v, str) and len(v.strip()) > 1 and v.strip().translate(clean._ARABIC_DIGITS)[0] == "0"
                           for v in vals)
        if leading_zero:
            return "text"                       # تليفون أو كود بصفر في الأول — يفضل زي ما هو
        if part == "header" and all(float(n).is_integer() for n in nums):
            return "int"
        return "number"
    return "text"


def _next_key(prefix: str, existing) -> str:
    used = {c.key for c in existing}
    i = 1
    while f"{prefix}{i}" in used:
        i += 1
    return f"{prefix}{i}"


def _label_near(grid, r, c):
    row = grid[r]
    for j in range(c - 1, max(-1, c - 1 - MAX_GAP), -1):
        if _wordy(row[j]):
            return label_text(row[j])
        if not _empty(row[j]):
            break
    if r > 0 and _wordy(grid[r - 1][c]):
        return label_text(grid[r - 1][c])
    return None


# ── الجدول ───────────────────────────────────────────────────────────────
def _find_table(grid):
    """(صف العناوين، [أعمدة العناوين]، آخر صف بنود) — الصف اللي فيه 3 عناوين أو أكتر وتحته أكبر عدد سطور أرقام."""
    best, best_score = None, 0
    for r, row in enumerate(grid[:80]):
        heads = [c for c, v in enumerate(row) if _wordy(v) and not _inline(v)]
        if len(heads) < 3:
            continue
        n, blanks, last = 0, 0, r
        for rr in range(r + 1, len(grid)):
            cells = [grid[rr][c] for c in heads]
            if all(_empty(v) for v in grid[rr]):
                blanks += 1
                if blanks > 2:
                    break
                continue
            if sum(_numeric(v) for v in cells) >= 2:
                n, blanks, last = n + 1, 0, rr
            else:
                break
        score = n * 10 + len(heads)
        if n and score > best_score:
            best, best_score = (r, heads, last), score
    return best


# ── «كلمة ← قيمة» ────────────────────────────────────────────────────────
def _below_row(grid, r, cells, stop) -> bool:
    """صف كلمات وتحته صف قيم؟ (3 كلمات أو أكتر من غير «:»، وتحتهم قيم فيها رقم أو تاريخ)."""
    if len(cells) < 3 or r + 1 >= stop:
        return False
    if not all(_wordy(v) and ":" not in v for _, v in cells):
        return False
    under = [grid[r + 1][c] for c, _ in cells]
    filled = [v for v in under if not _empty(v)]
    if len(filled) < 0.6 * len(cells):
        return False
    if any(isinstance(v, str) and v.strip().endswith(":") for v in grid[r + 1] if v):
        return False
    return any(_numeric(v) or _is_date(v) for v in filled)


def _pairs(grid, rows: range):
    """[(الكلمة، القيمة، مكان القيمة، الشكل)] في الصفوف دي."""
    out, skip_row = [], None
    for r in rows:
        if r >= len(grid) or r == skip_row:
            continue
        cells = [(c, v) for c, v in enumerate(grid[r]) if not _empty(v)]
        if _below_row(grid, r, cells, rows.stop):
            for c, v in cells:
                out.append((label_text(v), grid[r + 1][c], (r + 1, c), "below"))
            skip_row = r + 1
            continue
        i = 0
        while i < len(cells):
            c, v = cells[i]
            pair = _inline(v)
            if pair:
                out.append((pair[0], pair[1], None, "inline"))
                i += 1
                continue
            if _wordy(v) and len(label_text(v)) <= 40:
                nxt = cells[i + 1] if i + 1 < len(cells) else None
                if nxt and nxt[0] - c <= MAX_GAP and not (isinstance(nxt[1], str) and nxt[1].strip().endswith(":")):
                    if not _junk(nxt[1]):
                        out.append((label_text(v), nxt[1], (r, nxt[0]), "right"))
                    i += 2
                    continue
                if v.strip().endswith(":"):              # كلمة وقيمتها فاضية في النموذج
                    out.append((label_text(v), None, (r, c + 1), "right"))
            i += 1
    return [p for p in out if p[0]]


def detect(ws) -> Draft:
    """يقرا شيت النموذج ويطلّع كل حاجة ممكن تتعلّم عليها."""
    grid = _grid(ws)
    d = Draft(sheet=ws.title, grid=grid)
    table = _find_table(grid)
    head_stop = table[0] if table else min(len(grid), 40)
    for label, value, at, where in _pairs(grid, range(head_stop)):
        d.header.append(Candidate(_next_key("h", d.all), "header", label, value,
                                  _addr(*at) if at and where != "inline" else None, where,
                                  guess_type([value], label, "header"), True, label))
    if table:
        r, heads, last = table
        d.table_row, d.last_row = r, last
        for c in heads:
            label = label_text(grid[r][c])
            values = [grid[rr][c] for rr in range(r + 1, last + 1)]
            first = next((v for v in values if not _empty(v)), None)
            d.columns.append(Candidate(_next_key("c", d.all), "column", label, first, None, "column",
                                       guess_type(values, label, "column"), True, label))
        for label, value, at, where in _pairs(grid, range(last + 1, min(len(grid), last + 1 + FOOTER_ROWS))):
            if not _numeric(value) and value is not None:
                continue                            # تحت الجدول: الإجماليات أرقام (مش «مدير المشتريات: ....»)
            d.footer.append(Candidate(_next_key("f", d.all), "footer", label, value, None, where,
                                      "number", True, label))
    _default_required(d)
    return d


def _default_required(d: Draft):
    """أول رقم صحيح (رقم المستند) وأول تاريخ — والمستخدم يقدر يغيّر. والكلمات القصيرة أوي (زي «ت» للتليفون)
    أو الطويلة أوي (زي اسم الشركة جنب عنوان الشيت) مش متعلّم عليها."""
    real = [c for c in d.header if 3 <= len(c.labels[0]) <= 20]
    for c in d.header:
        if c not in real:
            c.use = False
    picks = []
    for kind in ("int", "date"):
        hit = next((c for c in real if c.type == kind and c.value is not None), None)
        if hit:
            picks.append(hit)
    picks += [c for c in real if c not in picks][: max(0, 2 - len(picks))]
    for c in picks:
        c.required = True


# ── كتابة ملف الإعدادات ─────────────────────────────────────────────────
def _s(v) -> str:
    return json.dumps(v, ensure_ascii=False)       # نص TOML (نفس قواعد الـ escape)


def _line(c: Candidate, with_cell: bool) -> str:
    parts = [f"labels = [{', '.join(_s(w) for w in c.labels)}]"]
    if c.type != "text":
        parts.append(f"type = {_s(c.type)}")
    if c.required:
        parts.append("required = true")
    if c.use:
        parts.append(f"column = {_s(c.name or c.labels[0])}")
    else:
        parts.append("output = false")
    if with_cell and c.cell:
        parts.append(f"cell = {_s(c.cell)}")
    return f"{c.key} = {{ {', '.join(parts)} }}"


def unique_names(d: Draft):
    """أسامي أعمدة الناتج لازم تبقى مختلفة (وإلا عمودين يبقوا واحد)."""
    seen = set()
    for c in d.all:
        if not c.use:
            continue
        base = clean_text(c.name) or c.labels[0]
        name, i = base, 2
        while name in seen:
            name, i = f"{base} {i}", i + 1
        c.name = name
        seen.add(name)


def to_toml(d: Draft, name: str = "من ملف نموذج", made_from: str = "") -> str:
    """ملف الإعدادات من العلامات — ويتقري بـ profile.load على طول."""
    unique_names(d)
    header = [c for c in d.header if c.use or c.required or c.key in d.checks.values()
              or (d.link and c.key in (d.link.get("key"), d.link.get("by_name")))]
    columns = [c for c in d.columns if c.use or c.key == d.checks.get("line_total")]
    footer = [c for c in d.footer if c.use or c.key in (d.checks.get("total"), *d.checks.get("plus", ()))]
    text_cols = [c for c in columns if c.type == "text"] or columns
    anchor = max(text_cols, key=lambda c: len(str(c.value or "")), default=None)
    end = []
    for c in d.footer:                              # كل كلمات الذيل (حتى اللي مش متعلّم عليها) بتقفل الجدول
        for w in c.labels:
            if w not in end:
                end.append(w)
    lines = ["# ملف إعدادات اتعمل من شيت نموذج" + (f": {made_from}" if made_from else ""),
             "# تقدر ترفعه تاني في «من ملف نموذج» ← «عندي إعدادات محفوظة» والعلامات ترجع زي ما هي.", "",
             f"name = {_s(name)}", f"description = {_s('اتعمل من شيت نموذج بالعلامات.')}", "", "[header]"]
    lines += [_line(c, True) for c in header]
    lines += ["", "[table]", f"anchor = [{', '.join(_s(w) for w in (anchor.labels if anchor else ['البيان']))}]"]
    if end:
        lines.append(f"end = [{', '.join(_s(w) for w in end)}]")
    lines += ["", "[table.columns]"] + [_line(c, False) for c in columns]
    if footer:
        lines += ["", "[footer]"] + [_line(c, False) for c in footer]
    if d.link and d.link.get("key"):
        lk = d.link
        lines += ["", "[link]", f"sheet = [{_s(lk['sheet'])}]", f"key = {_s(lk['key'])}",
                  f"key_column = [{_s(lk['key_column'])}]", f"name_column = [{_s(lk['name_column'])}]"]
        if lk.get("by_name"):
            lines.append(f"by_name = {_s(lk['by_name'])}")
        lines.append(f"column = {_s(lk.get('column') or 'الاسم من الملف المرجعي')}")
    checks = {k: v for k, v in d.checks.items() if v}
    if checks:
        lines += ["", "[checks]"]
        for k in ("doc_no", "total", "line_total"):
            if checks.get(k):
                lines.append(f"{k} = {_s(checks[k])}")
        if checks.get("plus"):
            lines.append(f"plus = [{', '.join(_s(k) for k in checks['plus'])}]")
    text = "\n".join(lines) + "\n"
    load(text)                                      # لو فيه غلط يبان هنا مش وقت الدمج
    return text


# ── العلامات ترجع من ملف محفوظ ───────────────────────────────────────────
def restore(d: Draft, spec) -> Draft:
    """يطبّق ملف إعدادات محفوظ على شيت النموذج: اللي اتلقى في الشيت ياخد علامته، والباقي يتضاف."""
    p = load(spec)
    for part, fields, items, prefix in (("header", p.header, d.header, "h"), ("column", p.columns, d.columns, "c"),
                                        ("footer", p.footer, d.footer, "f")):
        for c in items:
            c.use, c.required = False, False
        renamed = {}
        for key, f in fields.items():
            hit = next((c for c in items if c.key not in renamed.values() and matches(c.labels[0], *f.labels)), None)
            if hit is None:
                hit = Candidate(_next_key(prefix, d.all), part, f.labels[0], None, f.cell, "manual", f.type)
                items.append(hit)
            hit.use = f.column is not None
            hit.name = f.column or hit.label
            hit.required = f.required
            hit.extra = [w for w in f.labels if normalize(w) != normalize(label_text(hit.label))]
            if f.cell:
                hit.cell = f.cell
            renamed[key] = hit.key
        if part == "header":
            header_keys = renamed
        elif part == "column":
            column_keys = renamed
        else:
            footer_keys = renamed
    any_key = {**header_keys, **footer_keys}
    d.checks = {}
    for k, v in p.checks.items():
        if k == "plus":
            d.checks["plus"] = tuple(any_key[x] for x in v if x in any_key)
        elif k == "line_total":
            d.checks[k] = column_keys.get(v)
        else:
            d.checks[k] = any_key.get(v)
    if p.link:
        d.link = {"sheet": p.link["sheet"][0], "key": header_keys.get(p.link["key"]),
                  "key_column": p.link["key_column"][0], "name_column": p.link["name_column"][0],
                  "by_name": header_keys.get(p.link.get("by_name")), "column": p.link.get("column")}
    return d
