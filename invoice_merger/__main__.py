"""سطر الأوامر:

    python -m invoice_merger <الفولدر> [-p ملف_الإعدادات] [-r ملف_مرجعي.xlsx] [-o الناتج.xlsx] [--issues تقرير.xlsx]
    python -m invoice_merger --profiles          ← ملفات الإعدادات الجاهزة

-p: اسم ملف إعدادات من فولدر profiles (مثلاً «فواتير_مبيعات») أو مسار ملف .toml. الافتراضي: «مستخلصات».
"""
import argparse
import sys
import time
from pathlib import Path

from .merge import merge_folder, write_excel
from .profile import ProfileError, available, load


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    p = argparse.ArgumentParser(prog="invoice_merger", description="دمج ملفات Excel متفرّقة في جدول واحد")
    p.add_argument("folder", nargs="?", help="الفولدر اللي فيه الملفات (وفولدراتها)")
    p.add_argument("-p", "--profile", default=None, help="ملف الإعدادات (اسم من profiles أو مسار .toml)")
    p.add_argument("-r", "-c", "--reference", dest="reference", help="ملف مرجعي للربط (مثلاً المقاولين أو العملاء)")
    p.add_argument("-o", "--output", default="الناتج.xlsx", help="ملف الناتج")
    p.add_argument("--issues", help="ملف تقرير المشاكل (اختياري)")
    p.add_argument("--profiles", action="store_true", help="اعرض ملفات الإعدادات الجاهزة")
    a = p.parse_args(argv)
    if a.profiles:
        for name, path in available().items():
            print(f"  {Path(path).stem:<20} {name}")
        return 0
    if not a.folder or not Path(a.folder).is_dir():
        print(f"الفولدر مش موجود: {a.folder}")
        return 2
    try:
        profile = load(a.profile)
    except ProfileError as e:
        print(f"ملف الإعدادات: {e}")
        return 2
    t = time.perf_counter()
    res = merge_folder(a.folder, a.reference, profile)
    Path(a.output).parent.mkdir(parents=True, exist_ok=True)
    write_excel(res.items, a.output)
    if a.issues:
        Path(a.issues).parent.mkdir(parents=True, exist_ok=True)
        res.issues.to_excel(a.issues, index=False)
    s = res.stats
    print(f"✓ [{profile.name}] {s.get('items', 0):,} سطر من {s.get('sheets', 0)} شيت في {s.get('files', 0)} ملف "
          f"و{s.get('projects', 0)} فولدر — {time.perf_counter() - t:.1f} ثانية")
    print(f"  شيتات اتخطّت: {s.get('sheets_skipped', 0)} · مشاكل في التقرير: {len(res.issues)}")
    print(f"  الناتج: {a.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
