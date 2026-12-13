"""Command line entry point: one command, one workbook."""

from __future__ import annotations

import argparse
import os
import sys

from . import excel, reader, report

PACKAGE_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(PACKAGE_DIR)
DATA_DIR = os.path.join(PROJECT_DIR, "data")
DEFAULT_OUTPUT = os.path.join(PROJECT_DIR, "reports", "pos_report.xlsx")

DEMO_SALES = os.path.join(DATA_DIR, "sales_export_sample.xls")
DEMO_PURCHASES = os.path.join(DATA_DIR, "purchases_sample.xls")
DEMO_ITEMS = os.path.join(DATA_DIR, "items_sample.xlsx")


def _build_parser():
    parser = argparse.ArgumentParser(
        prog="pos-excel-reports",
        description=(
            "يحوّل تصدير الكاشير (فواتير البيع) لملف إكسل فيه مبيعات الأصناف، "
            "المشتريات، الأرصدة، وملخص شهري — مع التحقق من الإجمالي."
        ),
    )
    parser.add_argument("--sales", help="ملف تصدير المبيعات (.xls / .xlsx / .csv / .tsv)")
    parser.add_argument("--items", help="ملف الأصناف والرصيد")
    parser.add_argument("--purchases", help="ملف المشتريات (اختياري)")
    parser.add_argument("--out", default=DEFAULT_OUTPUT, help="مسار ملف الإكسل الناتج")
    parser.add_argument(
        "--demo",
        action="store_true",
        help="يشغّل المثال الموجود في مجلد data/ من غير أي مسارات",
    )
    parser.add_argument(
        "--arabic-digits",
        action="store_true",
        help="يضيف شيت زيادة 'نسخة عربية' بأرقام عربية هندية للطباعة والمشاركة",
    )
    parser.add_argument(
        "--month-first",
        action="store_true",
        help="اقرأ التواريخ شهر/يوم/سنة بدل يوم/شهر/سنة (الافتراضي مصري)",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="يرجع بكود خطأ لو الإجمالي المحسوب مش مطابق لصف الإجمالي",
    )
    parser.add_argument("--quiet", action="store_true", help="اطبع الملخص بس")
    return parser


def _fail(message):
    print(f"خطأ: {message}", file=sys.stderr)
    return 2


def _print_summary(result, output_path, verbose=True):
    totals = result["totals"]
    purchases = result["purchase_totals"]
    print("")
    print("=" * 62)
    print("  تقرير مبيعات من تصدير الكاشير")
    print("=" * 62)
    print(f"  {result['period_label']}")
    print(f"  المصدر: {os.path.basename(result['source_name'])}")
    if result["purchases_name"]:
        print(f"  المشتريات: {os.path.basename(result['purchases_name'])}")
    print("-" * 62)
    print(f"  سطور المبيعات      : {totals['lines']:>10,}")
    print(f"  الفواتير           : {totals['invoices']:>10,}")
    print(f"  العملاء            : {totals['customers']:>10,}")
    print(f"  الأصناف            : {totals['items']:>10,}")
    print(f"  الكمية المباعة     : {totals['qty']:>14,.2f}")
    print(f"  إجمالي المبيعات    : {totals['value']:>14,.2f}")
    print(f"  إجمالي المشتريات   : {purchases['value']:>14,.2f}")
    print(f"  الصافي             : {totals['value'] - purchases['value']:>14,.2f}")
    print("-" * 62)
    print("  التحقق من الأرقام")
    for check in result["checks"]:
        mark = "OK  " if check["ok"] else "FAIL"
        print(
            f"  [{mark}] {check['label']}: الملف {check['source']:,.2f} | "
            f"المحسوب {check['computed']:,.2f} | الفرق {check['diff']:,.2f}"
        )
    if not result["checks"]:
        print("  [ -- ] الملف مفيهوش صف إجمالي، فمفيش رقم أصلي نقارن بيه")
    print("-" * 62)
    if verbose:
        print("  أهم 5 أصناف بالمبيعات")
        for item in result["items"][:5]:
            print(f"    - {item['name'][:34]:<34} {item['value']:>12,.2f}")
        print("-" * 62)
    print(f"  الإكسل: {output_path}")
    print("=" * 62)
    print("")


def run(args):
    sales_path = args.sales
    items_path = args.items
    purchases_path = args.purchases

    demo = args.demo or not sales_path
    if demo:
        sales_path = sales_path or DEMO_SALES
        items_path = items_path or DEMO_ITEMS
        purchases_path = purchases_path or DEMO_PURCHASES

    for path in [sales_path, items_path, purchases_path]:
        if path and not os.path.exists(path):
            return _fail(f"الملف مش موجود: {path}")

    day_first = not args.month_first
    sales = reader.parse_sales(reader.read_table(sales_path), kind="بيع", day_first=day_first)

    purchases = None
    if purchases_path:
        purchases = reader.parse_sales(
            reader.read_table(purchases_path), kind="شراء", day_first=day_first
        )

    items = []
    if items_path:
        items = reader.parse_items(reader.read_table(items_path))

    result = report.build_report(
        sales,
        purchases=purchases,
        items=items,
        source_name=sales_path,
        purchases_name=purchases_path or "",
    )

    output_path = args.out
    directory = os.path.dirname(os.path.abspath(output_path))
    if directory:
        os.makedirs(directory, exist_ok=True)
    excel.write_report(output_path, result, arabic_digits=args.arabic_digits)

    _print_summary(result, output_path, verbose=not args.quiet)

    if args.strict and not result["ok"]:
        return 1
    return 0


def main(argv=None):
    parser = _build_parser()
    args = parser.parse_args(argv)
    return run(args)


if __name__ == "__main__":
    raise SystemExit(main())
