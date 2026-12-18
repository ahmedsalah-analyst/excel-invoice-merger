"""سطر الأوامر:

    python -m invoice_merger <فولدر المستخلصات> [-c ملف_المقاولين.xlsx] [-o الناتج.xlsx] [--issues تقرير.xlsx]
"""
import argparse
import sys
import time
from pathlib import Path

from .merge import merge_folder, write_excel


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    p = argparse.ArgumentParser(prog="invoice_merger", description="دمج مستخلصات مقاولي الباطن في جدول واحد")
    p.add_argument("folder", help="الفولدر اللي فيه فولدرات المشاريع")
    p.add_argument("-c", "--contractors", help="ملف المقاولين (شيت «المقاولين»، واختياري «النشاط»)")
    p.add_argument("-o", "--output", default="جدول مقاولات الباطن.xlsx", help="ملف الناتج")
    p.add_argument("--issues", help="ملف تقرير المشاكل (اختياري)")
    a = p.parse_args(argv)
    if not Path(a.folder).is_dir():
        print(f"الفولدر مش موجود: {a.folder}")
        return 2
    t = time.perf_counter()
    res = merge_folder(a.folder, a.contractors)
    Path(a.output).parent.mkdir(parents=True, exist_ok=True)
    write_excel(res.items, a.output)
    if a.issues:
        Path(a.issues).parent.mkdir(parents=True, exist_ok=True)
        res.issues.to_excel(a.issues, index=False)
    s = res.stats
    print(f"✓ {s.get('items', 0):,} بند من {s.get('sheets', 0)} مستخلص في {s.get('files', 0)} ملف "
          f"و{s.get('projects', 0)} مشروع — {time.perf_counter() - t:.1f} ثانية")
    print(f"  شيتات اتخطّت: {s.get('sheets_skipped', 0)} · مشاكل في التقرير: {len(res.issues)}")
    print(f"  الناتج: {a.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
