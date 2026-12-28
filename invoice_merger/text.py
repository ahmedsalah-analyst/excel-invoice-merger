"""تطبيع النص العربي + مطابقة تقريبية (fuzzy).

الشيتات اللي بيكتبها بشر مش بتلتزم بإملاء واحد: «أسم المشروع :» و«اسم المشروع»،
«قيمه التعاقد» و«قيمة التعاقد»، «الاعمال الاضافية» و«الأعمال الإضافية»…
فقبل أي مقارنة بنوحّد الحروف، وبعدين بنقارن بـ rapidfuzz بدل المساواة الحرفية.
"""
from __future__ import annotations

import re

from rapidfuzz import fuzz, process

_DIACRITICS = re.compile(r"[ؐ-ًؚ-ٰٟۖ-ۭ]")
_TRANSLATE = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ٱ": "ا", "ة": "ه", "ى": "ي", "ـ": "", "ؤ": "و", "ئ": "ي"})
_PUNCT = re.compile(r"[:：\-–—_/\\()\[\]{}.,،؛;*%#]+")
_SPACES = re.compile(r"\s+")

THRESHOLD = 85      # أقل درجة تشابه نعتبرها «نفس الكلمة»


def normalize(value) -> str:
    """نص للمقارنة بس (مش للعرض): من غير تشكيل ولا علامات، وبحروف موحّدة."""
    if value is None:
        return ""
    s = str(value)
    s = _DIACRITICS.sub("", s).translate(_TRANSLATE)
    s = _PUNCT.sub(" ", s)
    return _SPACES.sub(" ", s).strip().casefold()


def clean_text(value) -> str | None:
    """نص للعرض: مسافات موحّدة ومن غير فراغات في الأول والآخر. الفاضي → None."""
    if value is None:
        return None
    s = _SPACES.sub(" ", str(value).replace(" ", " ")).strip()
    return s or None


_AL = re.compile(r"(^| )ال(?=\S{2})")


def score(a, b) -> float:
    """درجة تشابه 0–100 بين نصين بعد التطبيع — و«ال» في أول الكلمة مش فارقة («وحده» = «الوحدة»)."""
    na, nb = normalize(a), normalize(b)
    if not na or not nb:
        return 0.0
    s = fuzz.ratio(na, nb)
    if s < 100:
        s = max(s, fuzz.ratio(_AL.sub(r"\1", na), _AL.sub(r"\1", nb)))
    return s


def matches(value, *candidates, threshold: int = THRESHOLD) -> bool:
    """النص ده يشبه أي واحد من المرشحين؟"""
    return any(score(value, c) >= threshold for c in candidates)


def starts_like(value, prefix, threshold: int = THRESHOLD) -> bool:
    """بداية النص تشبه prefix؟ (لعناوين زي «عقد رقم 223» أو «إجمالى الأعمال الإضافية»)."""
    nv, np_ = normalize(value), normalize(prefix)
    if not nv or not np_:
        return False
    return fuzz.ratio(nv[: len(np_)], np_) >= threshold


def best_match(value, choices: dict, threshold: int = THRESHOLD):
    """أقرب اختيار من {مفتاح: نص}. بيرجّع (المفتاح، الدرجة) أو (None، أعلى درجة)."""
    nv = normalize(value)
    if not nv or not choices:
        return None, 0.0
    normalized = {k: normalize(v) for k, v in choices.items()}
    hit = process.extractOne(nv, normalized, scorer=fuzz.ratio)
    if hit and hit[1] >= threshold:
        return hit[2], hit[1]
    return None, (hit[1] if hit else 0.0)
