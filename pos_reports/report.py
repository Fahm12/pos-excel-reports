"""Aggregate the cleaned lines into the numbers the report shows."""

from __future__ import annotations

import os
from collections import defaultdict

from .numbers import month_label, normalize

TOLERANCE = 0.01


def _new_group(name, code=""):
    return {
        "name": name,
        "code": code,
        "qty": 0.0,
        "value": 0.0,
        "invoices": set(),
        "customers": set(),
        "last_date": None,
    }


def _touch(group, line):
    group["qty"] += line.qty
    group["value"] += line.total
    if line.invoice:
        group["invoices"].add(line.invoice)
    if line.customer:
        group["customers"].add(normalize(line.customer))
    if line.date and (group["last_date"] is None or line.date > group["last_date"]):
        group["last_date"] = line.date


def _invoice_count(lines):
    invoices = {line.invoice for line in lines if line.invoice}
    if invoices:
        return len(invoices)
    # No invoice column: fall back to (date, customer) pairs.
    return len({(line.date, normalize(line.customer)) for line in lines})


def aggregate_lines(lines):
    """Per-item, per-customer and per-month aggregation for one export."""
    items = {}
    customers = {}
    months = {}

    for line in lines:
        key = line.item_key or normalize(line.item_name)
        group = items.get(key)
        if group is None:
            group = _new_group(line.item_name, line.item_code)
            items[key] = group
        elif not group["name"] and line.item_name:
            group["name"] = line.item_name
        _touch(group, line)

        customer_key = normalize(line.customer) or "غير محدد"
        group = customers.get(customer_key)
        if group is None:
            group = _new_group(line.customer or "غير محدد")
            group["reps"] = set()
            customers[customer_key] = group
        if line.rep:
            group["reps"].add(line.rep)
        _touch(group, line)

        month_key = line.month_key
        group = months.get(month_key)
        if group is None:
            group = _new_group(month_label(month_key))
            months[month_key] = group
        _touch(group, line)

    return items, customers, months


def _item_rows(items, total_value, total_qty):
    rows = []
    for group in items.values():
        qty = round(group["qty"], 3)
        value = round(group["value"], 2)
        rows.append(
            {
                "code": group["code"],
                "name": group["name"],
                "qty": qty,
                "value": value,
                "avg_price": round(value / qty, 4) if qty else 0.0,
                "share": round(value / total_value, 6) if total_value else 0.0,
                "invoices": len(group["invoices"]),
                "customers": len(group["customers"]),
                "last_date": group["last_date"],
                "qty_share": round(qty / total_qty, 6) if total_qty else 0.0,
            }
        )
    rows.sort(key=lambda row: row["value"], reverse=True)
    return rows


def _customer_rows(customers, total_value):
    rows = []
    for group in customers.values():
        value = round(group["value"], 2)
        rows.append(
            {
                "name": group["name"],
                "rep": " / ".join(sorted(group.get("reps", set()))),
                "invoices": len(group["invoices"]),
                "qty": round(group["qty"], 3),
                "value": value,
                "share": round(value / total_value, 6) if total_value else 0.0,
                "last_date": group["last_date"],
            }
        )
    rows.sort(key=lambda row: row["value"], reverse=True)
    return rows


def _month_rows(months, purchases_by_month):
    rows = []
    for key in sorted(months, key=lambda item: (item == "", item)):
        group = months[key]
        purchases = purchases_by_month.get(key, 0.0)
        value = round(group["value"], 2)
        rows.append(
            {
                "key": key,
                "label": group["name"],
                "invoices": len(group["invoices"]),
                "customers": len(group["customers"]),
                "qty": round(group["qty"], 3),
                "value": value,
                "purchases": round(purchases, 2),
                "net": round(value - purchases, 2),
            }
        )
    return rows


def _check(label, source, computed, is_money=True):
    if source is None:
        return None
    source = round(float(source), 2)
    computed = round(float(computed), 2)
    diff = round(source - computed, 2)
    return {
        "label": label,
        "source": source,
        "computed": computed,
        "diff": diff,
        "ok": abs(diff) <= TOLERANCE,
        "is_money": is_money,
    }


def _balance_rows(item_file, item_rows, purchase_rows):
    sold = {row["code"] or normalize(row["name"]): row for row in item_rows}
    bought = {row["code"] or normalize(row["name"]): row for row in purchase_rows}
    rows = []
    seen = set()

    for item in item_file:
        key = item.key
        seen.add(key)
        sold_row = sold.get(key)
        bought_row = bought.get(key)
        sold_qty = sold_row["qty"] if sold_row else 0.0
        bought_qty = bought_row["qty"] if bought_row else 0.0
        net = round(bought_qty - sold_qty, 3)
        price = item.price
        if price is None and sold_row and sold_row["qty"]:
            price = sold_row["avg_price"]
        note = ""
        if item.balance < 0:
            note = "رصيد سالب في ملف الأصناف — يستاهل مراجعة"
        elif item.balance + net < 0:
            note = "الحركة أكبر من الرصيد — راجع الجرد"
        if sold_qty == 0 and bought_qty == 0:
            note = note or "صنف بدون حركة في الفترة"
        rows.append(
            {
                "code": item.code,
                "name": item.name,
                "balance": round(item.balance, 3),
                "sold": round(sold_qty, 3),
                "purchased": round(bought_qty, 3),
                "net": net,
                "value_estimate": round(item.balance * price, 2) if price else 0.0,
                "note": note,
            }
        )

    for key, row in sold.items():
        if key in seen or not key:
            continue
        rows.append(
            {
                "code": row["code"],
                "name": row["name"],
                "balance": 0.0,
                "sold": round(row["qty"], 3),
                "purchased": round(bought.get(key, {}).get("qty", 0.0), 3),
                "net": round(bought.get(key, {}).get("qty", 0.0) - row["qty"], 3),
                "value_estimate": 0.0,
                "note": "متباع ومش موجود في ملف الأصناف",
            }
        )

    rows.sort(key=lambda row: row["sold"], reverse=True)
    return rows


def _period_label(lines):
    dates = sorted(line.date for line in lines if line.date)
    if not dates:
        return "الفترة غير محددة"
    first, last = dates[0], dates[-1]

    def show(value):
        return value.strftime("%d/%m/%Y")

    if first == last:
        return f"يوم {show(first)}"
    return f"من {show(first)} إلى {show(last)}"


def build_report(sales, purchases=None, items=None, source_name="", purchases_name=""):
    """Build every number the workbook and the console output need."""
    items = items or []
    sales_lines = sales.lines
    purchase_lines = purchases.lines if purchases else []

    sales_items, sales_customers, sales_months = aggregate_lines(sales_lines)
    purchase_items, _, purchase_months = aggregate_lines(purchase_lines)

    total_value = round(sum(line.total for line in sales_lines), 2)
    total_qty = round(sum(line.qty for line in sales_lines), 3)
    purchase_value = round(sum(line.total for line in purchase_lines), 2)
    purchase_qty = round(sum(line.qty for line in purchase_lines), 3)

    item_rows = _item_rows(sales_items, total_value, total_qty)
    customer_rows = _customer_rows(sales_customers, total_value)
    purchase_rows = _item_rows(purchase_items, purchase_value, purchase_qty)

    purchases_by_month = defaultdict(float)
    for key, group in purchase_months.items():
        purchases_by_month[key] += group["value"]
        if key not in sales_months:
            sales_months[key] = _new_group(month_label(key))
    month_rows = _month_rows(sales_months, purchases_by_month)

    invoice_count = _invoice_count(sales_lines)
    checks = []
    sales_check = _check("إجمالي المبيعات", sales.source_total, total_value)
    if sales_check:
        checks.append(sales_check)
    qty_check = _check("إجمالي الكمية", sales.source_qty, total_qty)
    if qty_check:
        checks.append(qty_check)
    if purchases is not None:
        purchase_check = _check("إجمالي المشتريات", purchases.source_total, purchase_value)
        if purchase_check:
            checks.append(purchase_check)

    notes = []
    if sales.repeated_headers:
        notes.append(f"اتشال {sales.repeated_headers} صف عنوان مكرر من نص الملف")
    if sales.totals_rows:
        notes.append(
            f"اتشال {len(sales.totals_rows)} صف إجمالي "
            f"(سطر {', '.join(str(row['row']) for row in sales.totals_rows)}) — "
            "الأرقام بتتحسب من السطور نفسها"
        )
    if sales.blank_rows:
        notes.append(f"اتشال {sales.blank_rows} صف فاضي")
    if sales.dropped_rows:
        notes.append(f"اتشال {sales.dropped_rows} صف مفيهوش كمية ولا قيمة")
    if sales.price_mismatches:
        notes.append(
            f"{sales.price_mismatches} سطر الكمية × السعر فيه مش مطابق للإجمالي — "
            "التقرير بيمشي على عمود الإجمالي زي الملف"
        )
    if sales.missing_columns:
        notes.append("أعمدة ناقصة في التصدير: " + "، ".join(sales.missing_columns))
    if not notes:
        notes.append("مفيش صفوف اتشالت — الملف كان نضيف")

    totals = {
        "value": total_value,
        "qty": total_qty,
        "invoices": invoice_count,
        "customers": len(customer_rows),
        "items": len(item_rows),
        "lines": len(sales_lines),
    }
    purchase_totals = {
        "value": purchase_value,
        "qty": purchase_qty,
        "invoices": _invoice_count(purchase_lines) if purchase_lines else 0,
        "items": len(purchase_rows),
        "lines": len(purchase_lines),
    }

    kpis = [
        ("عدد سطور المبيعات", totals["lines"]),
        ("عدد الفواتير", totals["invoices"]),
        ("عدد العملاء", totals["customers"]),
        ("عدد الأصناف", totals["items"]),
        ("إجمالي الكمية المباعة", totals["qty"]),
        ("إجمالي المبيعات", totals["value"]),
        ("إجمالي المشتريات", purchase_totals["value"]),
        ("صافي المبيعات بعد المشتريات", round(total_value - purchase_value, 2)),
        (
            "متوسط قيمة الفاتورة",
            round(total_value / invoice_count, 2) if invoice_count else 0.0,
        ),
        ("ملف المبيعات", os.path.basename(source_name) if source_name else "—"),
        (
            "ملف المشتريات",
            os.path.basename(purchases_name) if purchases_name else "مفيش",
        ),
    ]

    return {
        "period_label": _period_label(sales_lines),
        "source_name": source_name,
        "purchases_name": purchases_name,
        "lines": sales_lines,
        "items": item_rows,
        "customers": customer_rows,
        "months": month_rows,
        "purchases": purchase_rows,
        "balances": _balance_rows(items, item_rows, purchase_rows),
        "totals": totals,
        "purchase_totals": purchase_totals,
        "kpis": kpis,
        "checks": checks,
        "notes": notes,
        "ok": all(check["ok"] for check in checks) if checks else True,
    }
