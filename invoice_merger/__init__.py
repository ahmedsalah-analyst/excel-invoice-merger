"""دمج فواتير Excel — بيجمع مستخلصات مقاولي الباطن (فولدر لكل مشروع، ملف لكل مقاول،
شيت لكل مستخلص) في جدول واحد نضيف جاهز للتحليل."""
from .merge import MergeResult, merge_folder, write_excel

__all__ = ["MergeResult", "merge_folder", "write_excel"]
__version__ = "1.0.0"
