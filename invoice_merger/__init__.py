"""دمج فواتير Excel — بيجمع ملفات Excel متفرّقة (فولدرات ← ملفات ← شيتات) في جدول واحد نضيف.
شكل الملفات بيتوصف في ملف إعدادات (profiles/*.toml)، فالأداة بتشتغل على أي شكل:
مستخلصات مقاولي الباطن، فواتير مبيعات، أوامر شراء…"""
from .merge import MergeResult, merge_folder, write_excel
from .profile import Profile, ProfileError, load as load_profile

__all__ = ["MergeResult", "merge_folder", "write_excel", "Profile", "ProfileError", "load_profile"]
__version__ = "1.0.0"
