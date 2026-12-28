"""ملف الإعدادات (TOML): بيوصف شكل أي ملفات Excel عشان الأداة تقراها.

كل شكل (مستخلصات، فواتير مبيعات، أوامر شراء…) ليه ملف في فولدر profiles/ بيقول:
  [header]    خانات رأس الشيت: الكلمات اللي جنب كل خانة، ونوعها، واسم العمود في الناتج
  [table]     الكلمة اللي بتعرّف صف عناوين الجدول، وفين الجدول بيخلص، والسطور اللي تتخطّى
  [table.columns] / [table.triples]   أعمدة الجدول (والأعمدة اللي تحتها سابقة/حالية/إجمالية)
  [[sections]] / [groups]   أقسام الجدول وسطور العناوين جوّاه (اختياري)
  [footer]    خانات تحت الجدول (اختياري)
  [link]      ربط بملف مرجعي بكود أو باسم (اختياري)
  [checks]    فحوصات (اختياري): رقم المستند المتكرر، والإجمالي اللي مش بيساوي مجموع البنود
والأداة مش محتاجة أي تعديل في الكود عشان تقرا شكل جديد — ملف إعدادات جديد وخلاص.
"""
from __future__ import annotations

import re
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

PROFILES_DIR = Path(__file__).resolve().parent.parent / "profiles"
TYPES = ("text", "number", "int", "date", "percent")
DEFAULT_PROFILE = "مستخلصات"


class ProfileError(ValueError):
    """ملف الإعدادات فيه غلط — الرسالة بتقول فين بالظبط."""


@dataclass(frozen=True)
class Field:
    key: str
    labels: tuple
    type: str = "text"
    column: str | None = None          # None = بيتقرا بس ومش بيطلع في الناتج
    required: bool = False
    cell: str | None = None            # مكان القيمة في النموذج (مثلاً "C4") — لو الكلمة ماتلقتش


@dataclass(frozen=True)
class Triple:
    key: str
    labels: tuple
    parts: dict                        # {prev: (كلمات)، curr: …، total: …}
    columns: dict                      # {prev: "اسم العمود"، …}
    type: str = "number"


@dataclass
class Profile:
    name: str
    description: str = ""
    header: dict = field(default_factory=dict)
    anchor: tuple = ()
    end: tuple = ()
    skip: tuple = ()
    columns: dict = field(default_factory=dict)
    triples: dict = field(default_factory=dict)
    sections: list = field(default_factory=list)     # [(كود، اسم، كلمات)]
    section_columns: tuple = ()                       # (عمود الكود، عمود الاسم)
    default_section: int | None = None
    groups: dict | None = None                        # {split, columns, default}
    footer: dict = field(default_factory=dict)
    link: dict | None = None
    checks: dict = field(default_factory=dict)        # {doc_no, total, line_total}
    postprocess: str | None = None
    sample: str | None = None
    reference: str | None = None
    folder_column: str | None = None
    source: str = ""

    @property
    def required(self) -> tuple:
        return tuple(k for k, f in self.header.items() if f.required)

    def output_columns(self) -> list:
        """ترتيب أعمدة الناتج للملفات العامة (المستخلصات ليها ترتيبها الخاص في schema.COLUMNS)."""
        cols = ["id"]
        if self.folder_column:
            cols.append(self.folder_column)
        cols += [f.column for f in self.header.values() if f.column]
        if self.link and self.link.get("column"):
            cols.append(self.link["column"])
        cols += [c for c in self.section_columns if c]
        if self.groups:
            cols += list(self.groups["columns"])
        cols += [f.column for f in self.columns.values() if f.column]
        for t in self.triples.values():
            cols += [t.columns[p] for p in ("prev", "curr", "total") if t.columns.get(p)]
        cols += [f.column for f in self.footer.values() if f.column]
        cols.append("مكان الملف")
        seen, out = set(), []
        for c in cols:
            if c not in seen:
                seen.add(c)
                out.append(c)
        return out


_CELL = re.compile(r"^[A-Z]{1,3}[1-9]\d*$")


def _labels(value, where) -> tuple:
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list) or not value or not all(isinstance(v, str) and v.strip() for v in value):
        raise ProfileError(f"{where}: «labels» لازم تبقى كلمة أو قائمة كلمات")
    return tuple(v.strip() for v in value)


def _field(key, spec, where) -> Field:
    if isinstance(spec, (str, list)):
        spec = {"labels": spec}
    if not isinstance(spec, dict):
        raise ProfileError(f"{where}: لازم يبقى {{ labels = [...] }}")
    kind = spec.get("type", "text")
    if kind not in TYPES:
        raise ProfileError(f"{where}: النوع «{kind}» مش معروف — المتاح: {', '.join(TYPES)}")
    column = spec.get("column", key if spec.get("output", True) else None)
    if spec.get("output") is False:
        column = None
    cell = spec.get("cell")
    if cell is not None:
        cell = str(cell).strip().upper()
        if not _CELL.match(cell):
            raise ProfileError(f"{where}: «cell» لازم يبقى مكان خانة زي \"C4\"")
    return Field(key, _labels(spec.get("labels"), where), kind, column, bool(spec.get("required", False)), cell)


def _fields(table, where) -> dict:
    if table is None:
        return {}
    if not isinstance(table, dict):
        raise ProfileError(f"{where}: لازم يبقى جدول خانات")
    return {k: _field(k, v, f"{where}.{k}") for k, v in table.items()}


def parse(data: dict, source: str = "") -> Profile:
    p = Profile(name=str(data.get("name") or Path(source).stem or "ملف إعدادات"), source=source,
                description=str(data.get("description", "")), postprocess=data.get("postprocess"),
                sample=data.get("sample"), reference=data.get("reference"), folder_column=data.get("folder_column"))
    p.header = _fields(data.get("header"), "header")
    if not p.header:
        raise ProfileError("header: لازم يبقى فيه خانة واحدة على الأقل في رأس الشيت")
    if not p.required:
        raise ProfileError("header: علّم خانة واحدة على الأقل بـ required = true (عشان الأداة تعرف الشيت الصح)")
    table = data.get("table")
    if not isinstance(table, dict):
        raise ProfileError("table: الجزء ده ناقص — لازم يبقى فيه anchor و columns")
    p.anchor = _labels(table.get("anchor"), "table.anchor")
    p.end = _labels(table["end"], "table.end") if table.get("end") else ()
    p.skip = _labels(table["skip"], "table.skip") if table.get("skip") else ()
    p.columns = _fields(table.get("columns"), "table.columns")
    if not p.columns:
        raise ProfileError("table.columns: لازم يبقى فيه عمود واحد على الأقل")
    for key, spec in (table.get("triples") or {}).items():
        where = f"table.triples.{key}"
        parts = spec.get("parts") or {}
        if not parts:
            raise ProfileError(f"{where}: «parts» ناقصة (مثلاً prev / curr / total)")
        p.triples[key] = Triple(key, _labels(spec.get("labels"), where),
                                {k: _labels(v, f"{where}.parts.{k}") for k, v in parts.items()},
                                dict(spec.get("columns") or {}), spec.get("type", "number"))
    for i, s in enumerate(data.get("sections") or []):
        where = f"sections[{i + 1}]"
        if "code" not in s or "name" not in s:
            raise ProfileError(f"{where}: لازم يبقى فيه code و name")
        p.sections.append((int(s["code"]), str(s["name"]), _labels(s.get("labels", s["name"]), where)))
    if p.sections:
        sc = data.get("section_columns") or {}
        p.section_columns = (sc.get("code"), sc.get("name", "القسم"))
        p.default_section = int(data.get("default_section", p.sections[0][0]))
    g = data.get("groups")
    if g:
        cols = g.get("columns") or []
        if not 1 <= len(cols) <= 2:
            raise ProfileError("groups.columns: عمود أو عمودين (مثلاً العنصر والنطاق)")
        p.groups = {"split": tuple(g.get("split", ["—", " - ", "/"])), "columns": tuple(cols),
                    "default": g.get("default")}
    p.footer = _fields(data.get("footer"), "footer")
    link = data.get("link")
    if link:
        for k in ("sheet", "key", "key_column", "name_column"):
            if k not in link:
                raise ProfileError(f"link: «{k}» ناقص")
        if link["key"] not in p.header:
            raise ProfileError(f"link.key: «{link['key']}» مش من خانات الرأس")
        p.link = {"sheet": _labels(link["sheet"], "link.sheet"), "key": link["key"],
                  "key_column": _labels(link["key_column"], "link.key_column"),
                  "name_column": _labels(link["name_column"], "link.name_column"),
                  "by_name": link.get("by_name"), "column": link.get("column")}
    checks = data.get("checks") or {}
    for k, where_ok, what in (("doc_no", p.header, "خانات الرأس"), ("total", {**p.header, **p.footer}, "خانات الرأس أو الذيل"),
                              ("line_total", p.columns, "أعمدة الجدول")):
        if checks.get(k) is not None:
            if checks[k] not in where_ok:
                raise ProfileError(f"checks.{k}: «{checks[k]}» مش من {what}")
            p.checks[k] = checks[k]
    plus = checks.get("plus") or []
    plus = [plus] if isinstance(plus, str) else list(plus)
    for k in plus:
        if k not in p.header and k not in p.footer:
            raise ProfileError(f"checks.plus: «{k}» مش من خانات الرأس أو الذيل")
    if plus:
        p.checks["plus"] = tuple(plus)
    if ("total" in p.checks) != ("line_total" in p.checks):
        raise ProfileError("checks: «total» و«line_total» لازم يتكتبوا مع بعض (الإجمالي وعمود قيمة الصنف)")
    return p


def load(spec) -> Profile:
    """اسم ملف إعدادات من profiles/ («مستخلصات»)، أو مسار ملف .toml، أو نص/بايتات TOML."""
    if isinstance(spec, Profile):
        return spec
    if spec is None:
        spec = DEFAULT_PROFILE
    if isinstance(spec, bytes):
        spec = spec.decode("utf-8-sig")
    if isinstance(spec, str) and "\n" in spec:
        return parse(_toml(spec, "النص"), "")
    path = Path(spec)
    if not path.suffix:
        path = PROFILES_DIR / f"{spec}.toml"
    if not path.exists():
        raise ProfileError(f"ملف الإعدادات مش موجود: {path}")
    return parse(_toml(path.read_text(encoding="utf-8-sig"), path.name), str(path))


def _toml(text: str, where: str) -> dict:
    try:
        return tomllib.loads(text)
    except tomllib.TOMLDecodeError as e:
        raise ProfileError(f"{where}: صيغة TOML مش سليمة — {e}") from e


def available() -> dict:
    """{الاسم الظاهر: المسار} لكل ملفات الإعدادات الجاهزة."""
    out = {}
    for path in sorted(PROFILES_DIR.glob("*.toml")):
        try:
            out[load(str(path)).name] = str(path)
        except ProfileError:
            continue
    return out
