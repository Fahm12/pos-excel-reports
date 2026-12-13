"""Write the report workbook: Arabic RTL sheets, formatting, number formats."""

from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color="1F4E78")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="595959")
LABEL_FONT = Font(name="Calibri", size=11, bold=True, color="1F4E78")
BODY_FONT = Font(name="Calibri", size=11)
TOTAL_FONT = Font(name="Calibri", size=11, bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")

ARABIC_DIGITS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")


class NumberFormats:
    """Plain Excel number formats.

    Digit shape (123 vs ١٢٣) is a viewer setting in Excel, not a file
    property, so the workbook keeps real numbers and formats them with
    thousands separators. `--arabic-digits` adds a separate print copy with
    Arabic-Indic digits written as text.
    """

    money = "#,##0.00"
    money_dash = '#,##0.00;(#,##0.00);"-"'
    qty = "#,##0.###"
    integer = "#,##0"
    percent = "0.0%"
    date = "yyyy-mm-dd"


def arabic_number(value, decimals=2):
    """Format a number with Arabic-Indic digits, for the print copy."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return str(value)
    if float(value).is_integer() and decimals == 0:
        text = f"{value:,.0f}"
    else:
        text = f"{value:,.{decimals}f}"
    return text.translate(ARABIC_DIGITS)


def _widths(worksheet, widths):
    for index, width in enumerate(widths, start=1):
        worksheet.column_dimensions[get_column_letter(index)].width = width


def _title(worksheet, text, subtitle, span):
    worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    cell = worksheet.cell(row=1, column=1, value=text)
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center")
    worksheet.row_dimensions[1].height = 26
    if subtitle:
        worksheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
        cell = worksheet.cell(row=2, column=1, value=subtitle)
        cell.font = SUBTITLE_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _header_row(worksheet, row, headers):
    for index, header in enumerate(headers, start=1):
        cell = worksheet.cell(row=row, column=index, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    worksheet.row_dimensions[row].height = 30


def _write_row(worksheet, row, values, formats=None, fonts=None, fills=None, aligns=None,
               offset=0):
    for index, value in enumerate(values, start=1 + offset):
        cell = worksheet.cell(row=row, column=index, value=value)
        cell.border = BORDER
        cell.font = BODY_FONT
        if formats and index - 1 < len(formats) and formats[index - 1]:
            cell.number_format = formats[index - 1]
        if fonts and index - 1 < len(fonts) and fonts[index - 1]:
            cell.font = fonts[index - 1]
        if fills and index - 1 < len(fills) and fills[index - 1]:
            cell.fill = fills[index - 1]
        if aligns and index - 1 < len(aligns) and aligns[index - 1]:
            cell.alignment = aligns[index - 1]
        else:
            cell.alignment = RIGHT
    return row


def _finish_sheet(worksheet, header_row_index, last_row, last_column):
    worksheet.sheet_view.rightToLeft = True
    worksheet.freeze_panes = worksheet.cell(row=header_row_index + 1, column=1)
    if last_row > header_row_index:
        worksheet.auto_filter.ref = (
            f"A{header_row_index}:{get_column_letter(last_column)}{last_row}"
        )
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0


def _summary_sheet(workbook, report):
    worksheet = workbook.create_sheet("ملخص")
    worksheet.sheet_properties.tabColor = "1F4E78"
    _title(worksheet, "تقرير المبيعات والأرصدة", report["period_label"], 5)

    row = 4
    for index, header in enumerate(["الرقم", "البند", "القيمة"], start=1):
        cell = worksheet.cell(row=row, column=index, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    row += 1

    money_labels = {
        "إجمالي المبيعات",
        "إجمالي المشتريات",
        "صافي المبيعات بعد المشتريات",
        "متوسط قيمة الفاتورة",
    }
    for position, (label, value) in enumerate(report["kpis"], start=1):
        _write_row(
            worksheet,
            row,
            [position, label, value],
            formats=[NumberFormats.integer, None,
                     NumberFormats.money if label in money_labels else NumberFormats.integer],
            aligns=[CENTER, RIGHT, CENTER],
            fills=[None, None, None] if position % 2 == 0 else [ZEBRA_FILL] * 3,
        )
        worksheet.cell(row=row, column=3).font = TOTAL_FONT
        row += 1

    row += 1
    worksheet.cell(row=row, column=1, value="التحقق من الأرقام").font = TITLE_FONT
    row += 1
    headers = ["المصدر", "القيمة في الملف", "المحسوب من السطور", "الفرق", "الحالة"]
    for index, header in enumerate(headers, start=2):
        cell = worksheet.cell(row=row, column=index, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    worksheet.row_dimensions[row].height = 30
    row += 1

    if report["checks"]:
        for check in report["checks"]:
            is_money = check["label"] != "إجمالي الكمية"
            number_format = NumberFormats.money if is_money else NumberFormats.qty
            _write_row(
                worksheet,
                row,
                [
                    check["label"],
                    check["source"],
                    check["computed"],
                    check["diff"],
                    "مطابق ✔" if check["ok"] else "غير مطابق ✖",
                ],
                formats=[None, number_format, number_format, number_format, None],
                fills=[None, None, None, None, OK_FILL if check["ok"] else WARN_FILL],
                aligns=[RIGHT, CENTER, CENTER, CENTER, CENTER],
                offset=1,
            )
            row += 1
    else:
        cell = worksheet.cell(row=row, column=2, value="الملف مفيهوش صف إجمالي، فمفيش رقم أصلي نقارن بيه")
        cell.font = BODY_FONT
        cell.alignment = RIGHT
        worksheet.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        row += 1

    row += 1
    worksheet.cell(row=row, column=1, value="ملاحظات التنظيف").font = TITLE_FONT
    row += 1
    for note in report["notes"]:
        worksheet.cell(row=row, column=1, value="•").font = BODY_FONT
        worksheet.cell(row=row, column=1).alignment = CENTER
        cell = worksheet.cell(row=row, column=2, value=note)
        cell.font = BODY_FONT
        cell.alignment = RIGHT
        worksheet.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
        row += 1

    _widths(worksheet, [8, 34, 24, 24, 18, 18])
    worksheet.sheet_view.rightToLeft = True
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_setup.orientation = "portrait"
    worksheet.page_setup.fitToWidth = 1
    return worksheet


def _table_sheet(workbook, title, subtitle, headers, rows, formats, widths, tab_color,
                 total_row=None, aligns=None):
    worksheet = workbook.create_sheet(title)
    worksheet.sheet_properties.tabColor = tab_color
    _title(worksheet, title, subtitle, len(headers))
    header_index = 4
    _header_row(worksheet, header_index, headers)

    row = header_index + 1
    for position, values in enumerate(rows):
        fills = [ZEBRA_FILL] * len(values) if position % 2 else None
        _write_row(worksheet, row, values, formats=formats, fills=fills, aligns=aligns)
        row += 1

    if total_row is not None:
        _write_row(
            worksheet,
            row,
            total_row,
            formats=formats,
            fonts=[TOTAL_FONT] * len(total_row),
            fills=[TOTAL_FILL] * len(total_row),
            aligns=aligns,
        )
        row += 1

    _widths(worksheet, widths)
    _finish_sheet(worksheet, header_index, row - 1, len(headers))
    return worksheet


def _empty_sheet(workbook, title, message, tab_color):
    worksheet = workbook.create_sheet(title)
    worksheet.sheet_properties.tabColor = tab_color
    _title(worksheet, title, message, 3)
    worksheet.sheet_view.rightToLeft = True
    _widths(worksheet, [40, 20, 20])
    return worksheet


def _arabic_copy_sheet(workbook, report):
    """A print/share copy with Arabic-Indic digits written as text."""
    worksheet = workbook.create_sheet("نسخة عربية")
    worksheet.sheet_properties.tabColor = "404040"
    _title(worksheet, "ملخص للطباعة والمشاركة", "الأرقام بالأرقام العربية", 3)

    row = 4
    for index, header in enumerate(["البند", "القيمة"], start=1):
        cell = worksheet.cell(row=row, column=index, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    row += 1

    money_labels = {
        "إجمالي المبيعات",
        "إجمالي المشتريات",
        "صافي المبيعات بعد المشتريات",
        "متوسط قيمة الفاتورة",
    }
    for position, (label, value) in enumerate(report["kpis"], start=1):
        text = arabic_number(value, 2 if label in money_labels else 0)
        _write_row(
            worksheet,
            row,
            [label, text],
            aligns=[RIGHT, CENTER],
            fills=[None, None] if position % 2 == 0 else [ZEBRA_FILL] * 2,
        )
        row += 1

    row += 1
    worksheet.cell(row=row, column=1, value="ملخص شهري").font = TITLE_FONT
    worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    row += 1
    for index, header in enumerate(["الشهر", "المبيعات", "المشتريات"], start=1):
        cell = worksheet.cell(row=row, column=index, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    row += 1
    for month in report["months"]:
        _write_row(
            worksheet,
            row,
            [month["label"], arabic_number(month["value"]), arabic_number(month["purchases"])],
            aligns=[RIGHT, CENTER, CENTER],
        )
        row += 1

    row += 1
    worksheet.cell(row=row, column=1, value="أعلى الأصناف بالمبيعات").font = TITLE_FONT
    worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    row += 1
    for index, header in enumerate(["الصنف", "قيمة المبيعات", "الكمية"], start=1):
        cell = worksheet.cell(row=row, column=index, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    row += 1
    for item in report["items"][:5]:
        _write_row(
            worksheet,
            row,
            [item["name"], arabic_number(item["value"]), arabic_number(item["qty"], 0)],
            aligns=[RIGHT, CENTER, CENTER],
        )
        row += 1

    _widths(worksheet, [40, 22, 18])
    worksheet.sheet_view.rightToLeft = True
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_setup.fitToWidth = 1
    return worksheet


def write_report(path, report, arabic_digits=False):
    """Write the whole workbook and return the path."""
    workbook = Workbook()
    workbook.remove(workbook.active)

    _summary_sheet(workbook, report)

    totals = report["totals"]

    item_rows = [
        [
            item["code"],
            item["name"],
            item["qty"],
            item["value"],
            item["avg_price"],
            item["share"],
            item["invoices"],
            item["customers"],
            item["last_date"],
        ]
        for item in report["items"]
    ]
    _table_sheet(
        workbook,
        "مبيعات الأصناف",
        "مرتبة حسب قيمة المبيعات",
        ["كود الصنف", "الصنف", "الكمية", "قيمة المبيعات", "متوسط سعر الوحدة",
         "نسبة من المبيعات", "عدد الفواتير", "عدد العملاء", "آخر بيع"],
        item_rows,
        [None, None, NumberFormats.qty, NumberFormats.money, NumberFormats.money,
         NumberFormats.percent, NumberFormats.integer, NumberFormats.integer,
         NumberFormats.date],
        [12, 32, 12, 18, 21, 21, 13, 13, 13],
        "2E75B6",
        total_row=["الإجمالي", "", totals["qty"], totals["value"], None, 1.0,
                   totals["invoices"], totals["customers"], None],
    )

    customer_rows = [
        [
            customer["name"],
            customer["rep"],
            customer["invoices"],
            customer["qty"],
            customer["value"],
            customer["share"],
            customer["last_date"],
        ]
        for customer in report["customers"]
    ]
    _table_sheet(
        workbook,
        "مبيعات العملاء",
        "مرتبة حسب قيمة المبيعات",
        ["العميل", "المندوب", "عدد الفواتير", "الكمية", "قيمة المبيعات",
         "نسبة من المبيعات", "آخر بيع"],
        customer_rows,
        [None, None, NumberFormats.integer, NumberFormats.qty, NumberFormats.money,
         NumberFormats.percent, NumberFormats.date],
        [32, 22, 13, 12, 18, 21, 13],
        "548235",
        total_row=["الإجمالي", "", totals["invoices"], totals["qty"], totals["value"], 1.0, None],
    )

    if report["purchases"]:
        purchase_rows = [
            [
                purchase["code"],
                purchase["name"],
                purchase["qty"],
                purchase["value"],
                purchase["avg_price"],
                purchase["invoices"],
                purchase["last_date"],
            ]
            for purchase in report["purchases"]
        ]
        purchase_totals = report["purchase_totals"]
        _table_sheet(
            workbook,
            "المشتريات",
            "من ملف المشتريات، مرتبة حسب القيمة",
            ["كود الصنف", "الصنف", "الكمية", "قيمة المشتريات", "متوسط سعر الوحدة",
             "عدد الفواتير", "آخر شراء"],
            purchase_rows,
            [None, None, NumberFormats.qty, NumberFormats.money, NumberFormats.money,
             NumberFormats.integer, NumberFormats.date],
            [12, 32, 12, 18, 21, 13, 13],
            "C55A11",
            total_row=["الإجمالي", "", purchase_totals["qty"], purchase_totals["value"],
                       None, purchase_totals["invoices"], None],
        )
    else:
        _empty_sheet(
            workbook,
            "المشتريات",
            "مفيش ملف مشتريات ولا سطور شراء في التصدير",
            "C55A11",
        )

    balance_rows = [
        [
            balance["code"],
            balance["name"],
            balance["balance"],
            balance["sold"],
            balance["purchased"],
            balance["net"],
            balance["value_estimate"],
            balance["note"],
        ]
        for balance in report["balances"]
    ]
    _table_sheet(
        workbook,
        "الأرصدة",
        "الرصيد من ملف الأصناف مع حركة البيع والشراء",
        ["كود الصنف", "الصنف", "الرصيد (ملف الأصناف)", "المباع", "المشترى",
         "صافي الحركة", "قيمة تقديرية للرصيد", "ملاحظة"],
        balance_rows,
        [None, None, NumberFormats.qty, NumberFormats.qty, NumberFormats.qty,
         NumberFormats.qty, NumberFormats.money, None],
        [12, 32, 21, 13, 13, 15, 21, 34],
        "7030A0",
    )

    month_rows = [
        [
            month["label"],
            month["invoices"],
            month["customers"],
            month["qty"],
            month["value"],
            month["purchases"],
            month["net"],
        ]
        for month in report["months"]
    ]
    _table_sheet(
        workbook,
        "ملخص شهري",
        "المبيعات والمشتريات لكل شهر",
        ["الشهر", "عدد الفواتير", "عدد العملاء", "الكمية", "المبيعات", "المشتريات", "الصافي"],
        month_rows,
        [None, NumberFormats.integer, NumberFormats.integer, NumberFormats.qty,
         NumberFormats.money, NumberFormats.money, NumberFormats.money],
        [18, 15, 15, 13, 18, 18, 18],
        "BF8F00",
        total_row=["الإجمالي", totals["invoices"], totals["customers"], totals["qty"],
                   totals["value"], report["purchase_totals"]["value"],
                   round(totals["value"] - report["purchase_totals"]["value"], 2)],
    )

    cleaned_rows = [
        [
            line.row,
            line.date,
            line.invoice,
            line.customer,
            line.rep,
            line.item_code,
            line.item_name,
            line.qty,
            line.price,
            line.total,
            line.kind,
        ]
        for line in report["lines"]
    ]
    worksheet = _table_sheet(
        workbook,
        "بيانات منظفة",
        "كل سطر بعد التنظيف، ورقم السطر هو رقمه في الملف الأصلي",
        ["سطر الملف", "التاريخ", "رقم الفاتورة", "العميل", "المندوب", "كود الصنف",
         "الصنف", "الكمية", "السعر", "الإجمالي", "النوع"],
        cleaned_rows,
        [NumberFormats.integer, NumberFormats.date, None, None, None, None, None,
         NumberFormats.qty, NumberFormats.money, NumberFormats.money, None],
        [10, 13, 14, 30, 18, 12, 30, 10, 12, 14, 10],
        "808080",
    )
    worksheet.auto_filter.ref = f"A4:K{4 + len(cleaned_rows)}"

    if arabic_digits:
        _arabic_copy_sheet(workbook, report)

    workbook.save(path)
    return path
