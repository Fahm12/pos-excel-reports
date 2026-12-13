"""Read the raw POS exports and turn them into clean line records.

Real exports from these systems are not tidy tables:

* a title block (company name, report name, date range) sits above the header
* the header row repeats every page, in the middle of the data
* the last row is a totals row ("الإجمالي") with the same columns
* files ending in .xls are often an HTML table or tab-separated text, not a
  real BIFF workbook

`read_table` handles the container; `parse_sales` handles the mess.
"""

from __future__ import annotations

import csv
import io
import os
from dataclasses import dataclass, field
from html.parser import HTMLParser

from .numbers import normalize, parse_date, parse_number

# ---------------------------------------------------------------------------
# Column aliases. Keys are internal field names; values are Arabic and English
# header spellings seen in these exports (compared after `normalize`).
# ---------------------------------------------------------------------------
COLUMN_ALIASES = {
    "date": ["التاريخ", "تاريخ", "تاريخالفاتوره", "تاريخالفاتورة", "اليوم", "date"],
    "invoice": ["رقمالفاتوره", "رقمالفاتورة", "الفاتوره", "فاتوره", "رقمالمستند", "invoiceno", "invoice", "docno"],
    "customer": ["العميل", "اسمالعميل", "العميلالمورد", "المورد", "الاسم", "customer", "client", "supplier"],
    "rep": ["المندوب", "مندوب", "اسمالمناديب", "المحصل", "rep", "salesrep", "salesman"],
    "item_code": ["كودالصنف", "كودالمنتج", "كود", "الكود", "itemcode", "code", "sku"],
    "item_name": ["الصنف", "اسمالصنف", "المنتج", "اسمالمنتج", "البيان", "الوصف", "item", "itemname", "product", "description"],
    "qty": ["الكميه", "كميه", "العدد", "عدد", "الكميهالمباعه", "qty", "quantity", "qnty"],
    "price": ["السعر", "سعرالوحده", "سعرالبيع", "سعرالشراء", "سعر", "price", "unitprice", "rate"],
    "total": ["الاجمالي", "اجمالي", "القيمه", "المبلغ", "الصافي", "الاجماليبعدالخصم", "total", "amount", "value", "net"],
    "kind": ["النوع", "نوعالحركه", "نوعالفاتوره", "نوعالعملية", "type", "kind"],
}

TOTAL_ROW_WORDS = {
    "اجمالي",
    "الاجمالي",
    "اجماليعام",
    "الاجماليالعام",
    "المجموع",
    "مجموع",
    "الجمله",
    "total",
    "totals",
    "grandtotal",
    "sum",
}

HEADER_SCAN_ROWS = 40


class Table:
    """A rectangular table read out of a file, with where it came from."""

    def __init__(self, rows, source, sheet_name=None):
        self.rows = rows
        self.source = source
        self.sheet_name = sheet_name

    def __len__(self):
        return len(self.rows)


# ---------------------------------------------------------------------------
# Container readers
# ---------------------------------------------------------------------------
class _HTMLTableParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows = []
        self._row = None
        self._cell = None
        self._buffer = []

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self._row = []
        elif tag in ("td", "th"):
            self._cell = True
            self._buffer = []
        elif tag == "br" and self._cell:
            self._buffer.append(" ")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self._row is not None:
            text = "".join(self._buffer).strip()
            self._row.append(text)
            self._cell = None
            self._buffer = []
        elif tag == "tr" and self._row is not None:
            if any(cell != "" for cell in self._row):
                self.rows.append(self._row)
            self._row = None

    def handle_data(self, data):
        if self._cell:
            self._buffer.append(data)


def _decode(raw):
    for encoding in ("utf-8-sig", "cp1256", "utf-16", "latin-1"):
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return raw.decode("utf-8", errors="replace")


def _looks_like_html(raw):
    head = raw[:4096].lower()
    return b"<table" in head or b"<html" in head or b"<tr" in head


def _read_html(raw, source):
    parser = _HTMLTableParser()
    parser.feed(_decode(raw))
    parser.close()
    return Table(parser.rows, source)


def _read_delimited(raw, source):
    text = _decode(raw)
    lines = [line for line in text.splitlines() if line.strip()]
    if not lines:
        return Table([], source)
    sample = "\n".join(lines[:20])
    delimiter = "\t" if "\t" in sample else (";" if sample.count(";") > sample.count(",") else ",")
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = [[cell.strip() for cell in row] for row in reader]
    return Table([row for row in rows if any(cell != "" for cell in row)], source)


def _read_xlsx(path, source):
    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True, data_only=True)
    best = Table([], source)
    try:
        for sheet in workbook.worksheets:
            rows = [list(row) for row in sheet.iter_rows(values_only=True)]
            rows = [row for row in rows if any(cell not in (None, "") for cell in row)]
            if len(rows) > len(best.rows):
                best = Table(rows, source, sheet.title)
    finally:
        workbook.close()
    return best


def _read_xls(raw, source):
    try:
        import xlrd
    except ImportError:  # pragma: no cover - dependency is in requirements
        return None
    try:
        book = xlrd.open_workbook(file_contents=raw)
    except Exception:
        return None
    best = Table([], source)
    for sheet in book.sheets():
        rows = []
        for index in range(sheet.nrows):
            row = []
            for cell in sheet.row(index):
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        row.append(xlrd.xldate_as_datetime(cell.value, book.datemode))
                        continue
                    except (ValueError, OverflowError):
                        pass
                row.append(cell.value)
            rows.append(row)
        rows = [row for row in rows if any(cell not in (None, "") for cell in row)]
        if len(rows) > len(best.rows):
            best = Table(rows, source, sheet.name)
    return best


def read_table(path):
    """Read any supported export into a `Table`."""
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    source = os.path.basename(path)
    extension = os.path.splitext(path)[1].lower()
    with open(path, "rb") as handle:
        raw = handle.read()

    if extension in (".xlsx", ".xlsm"):
        return _read_xlsx(path, source)

    if extension == ".xls":
        table = _read_xls(raw, source)
        if table is not None and table.rows:
            return table
        # Many systems write an HTML table or plain text with an .xls name.
        if _looks_like_html(raw):
            return _read_html(raw, source)
        return _read_delimited(raw, source)

    if _looks_like_html(raw):
        return _read_html(raw, source)
    return _read_delimited(raw, source)


# ---------------------------------------------------------------------------
# Sales / purchases parsing
# ---------------------------------------------------------------------------
@dataclass
class Line:
    row: int
    date: object = None
    invoice: str = ""
    customer: str = ""
    rep: str = ""
    item_code: str = ""
    item_name: str = ""
    qty: float = 0.0
    price: float = 0.0
    total: float = 0.0
    kind: str = "بيع"

    @property
    def month_key(self):
        if self.date is None:
            return ""
        return f"{self.date.year:04d}-{self.date.month:02d}"

    @property
    def item_key(self):
        return self.item_code or normalize(self.item_name)


@dataclass
class ParsedExport:
    lines: list = field(default_factory=list)
    source_total: float = None
    source_qty: float = None
    totals_rows: list = field(default_factory=list)
    repeated_headers: int = 0
    blank_rows: int = 0
    dropped_rows: int = 0
    header_row: int = 0
    columns: dict = field(default_factory=dict)
    title_lines: list = field(default_factory=list)
    missing_columns: list = field(default_factory=list)
    price_mismatches: int = 0

    @property
    def total_value(self):
        return round(sum(line.total for line in self.lines), 2)

    @property
    def total_qty(self):
        return round(sum(line.qty for line in self.lines), 3)


def _cell(row, index):
    if index is None or index >= len(row):
        return None
    value = row[index]
    if isinstance(value, str):
        value = value.strip()
        return value or None
    return value


def _header_hits(row):
    hits = 0
    matched = {}
    for position, cell in enumerate(row):
        token = normalize(cell)
        if not token:
            continue
        for name, aliases in COLUMN_ALIASES.items():
            if name in matched:
                continue
            if token in aliases or any(token == alias for alias in aliases):
                matched[name] = position
                hits += 1
                break
    return hits, matched


def find_header(rows, scan=HEADER_SCAN_ROWS):
    """Return (row_index, column_map) for the best-looking header row."""
    best = (None, {}, 0)
    for index, row in enumerate(rows[:scan]):
        hits, matched = _header_hits(row)
        if hits > best[2]:
            best = (index, matched, hits)
    if best[0] is None or best[2] < 2:
        return None, {}
    return best[0], best[1]


def _is_total_row(row, columns):
    watched = []
    for name in ("date", "invoice", "customer", "item_name", "item_code"):
        position = columns.get(name)
        if position is not None and position < len(row):
            watched.append(row[position])
    if not watched:
        watched = row[:3]
    for cell in watched:
        token = normalize(cell)
        if token and token in TOTAL_ROW_WORDS:
            return True
    return False


def parse_sales(table, kind="بيع", day_first=True):
    """Clean a sales/purchases export into `Line` records plus its own totals."""
    rows = table.rows
    header_row, columns = find_header(rows)
    result = ParsedExport(header_row=header_row, columns=dict(columns))

    if header_row is None:
        raise ValueError(
            f"{table.source}: could not find a header row. Expected columns such as "
            "التاريخ / الصنف / الكمية / السعر / الإجمالي."
        )

    result.title_lines = [
        " ".join(str(cell) for cell in row if cell not in (None, ""))
        for row in rows[:header_row]
        if any(cell not in (None, "") for cell in row)
    ]
    result.missing_columns = [
        name for name in ("item_name", "qty") if name not in columns
    ]

    header_signature = normalize("".join(str(cell) for cell in rows[header_row] if cell))

    for offset, row in enumerate(rows[header_row + 1 :], start=header_row + 1):
        if not any(cell not in (None, "") for cell in row):
            result.blank_rows += 1
            continue

        signature = normalize("".join(str(cell) for cell in row if cell not in (None, "")))
        hits, _ = _header_hits(row)
        if hits >= 2 and (signature == header_signature or hits >= 3):
            result.repeated_headers += 1
            continue

        if _is_total_row(row, columns):
            total_value = parse_number(_cell(row, columns.get("total")))
            total_qty = parse_number(_cell(row, columns.get("qty")))
            if total_value is None:
                numbers = [parse_number(cell) for cell in row]
                numbers = [value for value in numbers if value is not None]
                total_value = numbers[-1] if numbers else None
            result.totals_rows.append(
                {"row": offset + 1, "value": total_value, "qty": total_qty}
            )
            if total_value is not None:
                result.source_total = (result.source_total or 0.0) + total_value
            if total_qty is not None:
                result.source_qty = (result.source_qty or 0.0) + total_qty
            continue

        item_name = _cell(row, columns.get("item_name"))
        qty = parse_number(_cell(row, columns.get("qty")))
        price = parse_number(_cell(row, columns.get("price")))
        total = parse_number(_cell(row, columns.get("total")))

        if item_name is None and qty is None and total is None:
            result.dropped_rows += 1
            continue
        if qty is None and total is None:
            result.dropped_rows += 1
            continue

        qty = qty or 0.0
        if total is None:
            total = round(qty * (price or 0.0), 2)
        elif price is not None and abs(qty * price - total) > 0.01:
            result.price_mismatches += 1
        if price is None and qty:
            price = round(total / qty, 4)

        line = Line(
            row=offset + 1,
            date=parse_date(_cell(row, columns.get("date")), day_first=day_first),
            invoice=str(_cell(row, columns.get("invoice")) or "").strip(),
            customer=str(_cell(row, columns.get("customer")) or "").strip(),
            rep=str(_cell(row, columns.get("rep")) or "").strip(),
            item_code=str(_cell(row, columns.get("item_code")) or "").strip(),
            item_name=str(item_name or "").strip(),
            qty=qty,
            price=price or 0.0,
            total=total,
            kind=kind,
        )
        result.lines.append(line)

    return result


# ---------------------------------------------------------------------------
# Items / balance file
# ---------------------------------------------------------------------------
ITEM_ALIASES = {
    "code": ["كودالصنف", "كود", "الكود", "كودالمنتج", "code", "itemcode", "sku"],
    "name": ["الصنف", "اسمالصنف", "المنتج", "اسمالمنتج", "البيان", "item", "itemname", "product"],
    "balance": ["الرصيد", "رصيد", "رصيدالصنف", "الرصيدالحالي", "الكميه", "الكميهالحاليه", "balance", "stock", "onhand"],
    "price": ["السعر", "سعرالبيع", "سعر", "price", "unitprice"],
    "unit": ["الوحده", "الوحدهالقياسيه", "unit"],
}


@dataclass
class ItemRow:
    code: str = ""
    name: str = ""
    balance: float = 0.0
    price: float = None
    unit: str = ""

    @property
    def key(self):
        return self.code or normalize(self.name)


def parse_items(table):
    """Read the items/balance export."""
    rows = table.rows
    header_row = None
    columns = {}
    for index, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        matched = {}
        for position, cell in enumerate(row):
            token = normalize(cell)
            if not token:
                continue
            for name, aliases in ITEM_ALIASES.items():
                if name in matched:
                    continue
                if token in aliases:
                    matched[name] = position
                    break
        if "name" in matched and len(matched) >= 2 and (
            header_row is None or len(matched) > len(columns)
        ):
            header_row, columns = index, matched
    if header_row is None:
        raise ValueError(
            f"{table.source}: could not find the items header (expected كود / الصنف / الرصيد)."
        )

    items = []
    for row in rows[header_row + 1 :]:
        if not any(cell not in (None, "") for cell in row):
            continue
        if _is_total_row(row, columns):
            continue
        name = _cell(row, columns.get("name"))
        if name is None:
            continue
        items.append(
            ItemRow(
                code=str(_cell(row, columns.get("code")) or "").strip(),
                name=str(name).strip(),
                balance=parse_number(_cell(row, columns.get("balance"))) or 0.0,
                price=parse_number(_cell(row, columns.get("price"))),
                unit=str(_cell(row, columns.get("unit")) or "").strip(),
            )
        )
    return items
