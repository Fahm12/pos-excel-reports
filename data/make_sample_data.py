"""Build the small sample exports that ship with the repo.

The shapes are copied from the exports Fahmy gets out of the company's POS:

* sales: an HTML table saved as .xls, with a title block, a header row that
  repeats on page breaks, and a totals row at the end
* purchases: tab-separated text saved as .xls
* items: a real .xlsx workbook with the balance column

Run from the repo root:  python data/make_sample_data.py
"""

import os

from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))

ITEMS = [
    ("1001", "زيت ذرة 5 لتر", "كرتونة", 320.00, 48),
    ("1002", "سكر 1 كجم", "شيكارة", 38.00, 260),
    ("1003", "أرز مصري 1 كجم", "شيكارة", 32.50, 180),
    ("1004", "دقيق فاخر 10 كجم", "شيكارة", 145.00, 64),
    ("1005", "شاي 250 جم", "كرتونة", 62.00, 120),
    ("1006", "نسكافيه 100 جم", "علبة", 175.00, 30),
    ("1007", "صلصة طماطم 1 كجم", "كرتونة", 27.00, 210),
    ("1008", "مكرونة 400 جم", "كرتونة", 19.50, 340),
    ("1009", "عسل نحل 500 جم", "علبة", 210.00, 18),
    ("1010", "جبنة رومي 1 كجم", "كيلو", 390.00, 12),
]
ITEM_BY_CODE = {code: (name, unit, price, balance) for code, name, unit, price, balance in ITEMS}

REPS = ["أحمد سمير", "محمود عبد الله"]

SALES = [
    ("2026-11-01", "5001", "كافيه النيل", 0, [("1001", 4), ("1002", 10), ("1005", 3)]),
    ("2026-11-02", "5002", "مطعم أبو طارق", 1, [("1004", 2), ("1003", 15), ("1007", 6)]),
    ("2026-11-03", "5003", "حلويات الشرق", 0, [("1002", 25), ("1004", 4), ("1009", 2)]),
    ("2026-11-05", "5004", "كافيه السلام", 1, [("1006", 2), ("1005", 4), ("1008", 10)]),
    ("2026-11-08", "5005", "مطعم البركة", 0, [("1003", 20), ("1007", 12)]),
    ("2026-11-10", "5006", "حلويات النعمة", 1, [("1002", 30), ("1004", 6), ("1010", 1)]),
    ("2026-11-12", "5007", "كافيه النيل", 0, [("1001", 3), ("1008", 8)]),
    ("2026-11-15", "5008", "مطعم أبو طارق", 1, [("1007", 10), ("1003", 12), ("1005", 2)]),
    ("2026-11-18", "5009", "حلويات الشرق", 0, [("1002", 18), ("1009", 3)]),
    ("2026-11-21", "5010", "كافيه السلام", 1, [("1006", 3), ("1008", 14), ("1002", 8)]),
    ("2026-11-24", "5011", "مطعم البركة", 0, [("1001", 5), ("1007", 8)]),
    ("2026-11-27", "5012", "حلويات النعمة", 1, [("1004", 5), ("1002", 22), ("1010", 2)]),
    ("2026-11-30", "5013", "كافيه النيل", 0, [("1005", 5), ("1008", 12), ("1003", 10)]),
    ("2026-12-02", "5014", "مطعم أبو طارق", 1, [("1004", 3), ("1007", 9), ("1003", 14)]),
    ("2026-12-04", "5015", "حلويات الشرق", 0, [("1002", 20), ("1009", 4), ("1004", 3)]),
    ("2026-12-05", "5016", "كافيه السلام", 1, [("1006", 4), ("1005", 3)]),
    ("2026-12-06", "5017", "مطعم البركة", 0, [("1001", 6), ("1003", 18), ("1007", 10)]),
    ("2026-12-07", "5018", "حلويات النعمة", 1, [("1002", 26), ("1010", 1), ("1009", 2)]),
]

PURCHASES = [
    ("2026-11-04", "7001", "شركة النيل للتوريدات", [("1001", 12, 300.00), ("1002", 60, 34.00)]),
    ("2026-11-09", "7002", "مخازن الدولية", [("1003", 40, 29.00), ("1007", 50, 24.00)]),
    ("2026-11-16", "7003", "شركة النيل للتوريدات", [("1004", 12, 132.00), ("1008", 60, 17.00)]),
    ("2026-11-25", "7004", "مخازن الدولية", [("1005", 20, 55.00), ("1006", 8, 160.00)]),
    ("2026-12-01", "7005", "شركة النيل للتوريدات", [("1002", 80, 34.00), ("1009", 6, 190.00)]),
    ("2026-12-06", "7006", "مخازن الدولية", [("1010", 3, 350.00), ("1001", 10, 300.00)]),
]

ARABIC_DIGITS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")


def arabic(value, decimals=2):
    return f"{value:,.{decimals}f}".translate(ARABIC_DIGITS)


def money(value):
    return f"{value:.2f}"


def sales_rows():
    rows = []
    for date, invoice, customer, rep_index, lines in SALES:
        for code, qty in lines:
            name, _unit, price, _balance = ITEM_BY_CODE[code]
            rows.append(
                {
                    "date": date,
                    "invoice": invoice,
                    "customer": customer,
                    "rep": REPS[rep_index],
                    "code": code,
                    "name": name,
                    "qty": qty,
                    "price": price,
                    "total": round(qty * price, 2),
                }
            )
    return rows


def write_sales_xls(path):
    rows = sales_rows()
    total_qty = sum(row["qty"] for row in rows)
    total_value = round(sum(row["total"] for row in rows), 2)

    header = ["التاريخ", "رقم الفاتورة", "العميل", "المندوب", "كود الصنف",
              "الصنف", "الكمية", "السعر", "الإجمالي"]

    def html_row(cells, tag="td"):
        return "<tr>" + "".join(f"<{tag}>{cell}</{tag}>" for cell in cells) + "</tr>"

    def line_row(row):
        return html_row([
            row["date"].replace("-", "/")[8:10] + "/" + row["date"].replace("-", "/")[5:7] + "/" + row["date"][:4],
            row["invoice"],
            row["customer"],
            row["rep"],
            row["code"],
            row["name"],
            f"{row['qty']}",
            money(row["price"]),
            money(row["total"]),
        ])

    parts = [
        "<html dir=\"rtl\"><head><meta charset=\"utf-8\">",
        "<title>تقرير فواتير البيع</title></head><body>",
        "<table border=\"1\" cellspacing=\"0\">",
        '<tr><td colspan="9"><b>شركة الدولية للتوزيع</b></td></tr>',
        '<tr><td colspan="9">تقرير فواتير البيع - من 01/11/2026 إلى 07/12/2026</td></tr>',
        '<tr><td colspan="9">الخط: كفر الشيخ</td></tr>',
        html_row(header, tag="th"),
    ]
    split = len(rows) // 2
    for row in rows[:split]:
        parts.append(line_row(row))
    parts.append(html_row(header, tag="th"))  # header repeats at the page break
    parts.append("<tr><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>")
    for row in rows[split:]:
        parts.append(line_row(row))
    parts.append(html_row([
        "الإجمالي", "", "", "", "", "",
        arabic(total_qty, 0), "", arabic(total_value),
    ]))
    parts += ["</table>", "</body></html>"]

    with open(path, "w", encoding="utf-8") as handle:
        handle.write("\n".join(parts))
    return total_value, total_qty


def write_purchases_xls(path):
    header = ["التاريخ", "رقم الفاتورة", "المورد", "كود الصنف", "الصنف",
              "الكمية", "السعر", "الإجمالي"]
    lines = [("\t".join(header))]
    total_qty = 0
    total_value = 0.0
    for date, invoice, supplier, items in PURCHASES:
        for code, qty, price in items:
            name = ITEM_BY_CODE[code][0]
            line_total = round(qty * price, 2)
            total_qty += qty
            total_value += line_total
            lines.append("\t".join([
                date.replace("-", "/")[8:10] + "/" + date.replace("-", "/")[5:7] + "/" + date[:4],
                invoice, supplier, code, name, str(qty), money(price), money(line_total),
            ]))
    lines.append("\t".join(["الإجمالي", "", "", "", "", str(total_qty), "", money(round(total_value, 2))]))
    with open(path, "w", encoding="utf-8") as handle:
        handle.write("\n".join(lines) + "\n")
    return round(total_value, 2), total_qty


def write_items_xlsx(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "الأصناف"
    sheet.sheet_view.rightToLeft = True
    sheet["A1"] = "ملف الأصناف والأرصدة"
    from openpyxl.styles import Font
    sheet["A1"].font = Font(bold=True, size=13)
    headers = ["كود الصنف", "الصنف", "الوحدة", "سعر البيع", "الرصيد"]
    for index, header in enumerate(headers, start=1):
        sheet.cell(row=3, column=index, value=header)
    for row_index, (code, name, unit, price, balance) in enumerate(ITEMS, start=4):
        sheet.cell(row=row_index, column=1, value=code)
        sheet.cell(row=row_index, column=2, value=name)
        sheet.cell(row=row_index, column=3, value=unit)
        sheet.cell(row=row_index, column=4, value=price).number_format = "#,##0.00"
        sheet.cell(row=row_index, column=5, value=balance).number_format = "#,##0"
    for column, width in zip("ABCDE", [12, 30, 10, 12, 10]):
        sheet.column_dimensions[column].width = width
    workbook.save(path)


def main():
    sales_value, sales_qty = write_sales_xls(os.path.join(HERE, "sales_export_sample.xls"))
    purchase_value, purchase_qty = write_purchases_xls(os.path.join(HERE, "purchases_sample.xls"))
    write_items_xlsx(os.path.join(HERE, "items_sample.xlsx"))
    print(f"sales      : {sales_value:,.2f} over {sales_qty:,} units")
    print(f"purchases  : {purchase_value:,.2f} over {purchase_qty:,} units")


if __name__ == "__main__":
    main()
