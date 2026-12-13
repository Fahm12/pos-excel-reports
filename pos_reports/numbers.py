"""Parsing helpers for the Arabic text and numbers found in POS exports.

The exports that come out of Arabic accounting systems mix Western and
Arabic-Indic digits, use Arabic thousands/decimal separators, and write
negatives as "50-" or "(50)". Everything here normalises those forms before
any arithmetic happens.
"""

from __future__ import annotations

import datetime as _dt
import re

ARABIC_INDIC = "٠١٢٣٤٥٦٧٨٩"
EASTERN_ARABIC = "۰۱۲۳۴۵۶۷۸۹"

_DIGITS = {ord(ch): str(i) for i, ch in enumerate(ARABIC_INDIC)}
_DIGITS.update({ord(ch): str(i) for i, ch in enumerate(EASTERN_ARABIC)})

# Arabic thousands separator, Arabic comma, non-breaking spaces, ASCII comma.
_THOUSANDS = "\u066c\u060c\u00a0\u202f,"
# Arabic decimal separator, ASCII dot.
_DECIMALS = "\u066b."

_DIACRITICS_RE = re.compile(r"[\u0610-\u061a\u064b-\u065f\u0670\u06d6-\u06ed\u0640]")
_HEADER_NOISE_RE = re.compile(r"[^0-9a-z\u0621-\u064a]+")

# Currency and unit words that show up inside number cells.
_CURRENCY_RE = re.compile(
    r"(ج\.?م|جنيه|ر\.?س|ريال|درهم|دينار|دولار|EGP|LE|USD|SAR|AED)",
    re.IGNORECASE,
)


def to_ascii_digits(text):
    """Turn Arabic-Indic (٠١٢) and Eastern-Arabic (۰۱۲) digits into 0-9."""
    if text is None:
        return ""
    return str(text).translate(_DIGITS)


def normalize(text):
    """Normalise a header or a name so look-alike spellings compare equal.

    Used for header detection and for grouping customers/items that the
    system spells with different hamza/alef/ya/ta-marbuta forms.
    """
    if text is None:
        return ""
    value = to_ascii_digits(text)
    value = _DIACRITICS_RE.sub("", value)
    value = (
        value.replace("أ", "ا")
        .replace("إ", "ا")
        .replace("آ", "ا")
        .replace("ٱ", "ا")
        .replace("ى", "ي")
        .replace("ئ", "ي")
        .replace("ؤ", "و")
        .replace("ة", "ه")
    )
    value = value.lower()
    return _HEADER_NOISE_RE.sub("", value)


def parse_number(value):
    """Return a float for any numeric cell, or None when it is not a number.

    Accepts ints/floats, Arabic-Indic digits, "1,234.50", "١٬٢٣٤٫٥٠",
    "1.234,50" (comma decimal), "50-", "(50)", and cells with a currency word.
    """
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, _dt.datetime):
        return None

    text = to_ascii_digits(value).strip()
    if not text:
        return None

    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1]
    if text.endswith("-"):
        negative = True
        text = text[:-1]

    text = _CURRENCY_RE.sub("", text)
    text = text.replace("٪", "%").replace(" ", "").replace("\u00a0", "")

    if text.endswith("%"):
        return None

    text = text.replace("\u066c", "").replace("\u060c", "")
    text = text.replace("\u066b", ".")

    has_comma = "," in text
    has_dot = "." in text
    if has_comma and has_dot:
        if text.rfind(",") > text.rfind("."):
            # 1.234,50 -> comma is the decimal separator
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif has_comma:
        parts = text.split(",")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) <= 3):
            text = text.replace(",", "")  # 1,234 / 1,234,567
        else:
            text = text.replace(",", ".")  # 12,5

    text = text.strip()
    if not re.fullmatch(r"[+-]?\d*\.?\d*", text) or text in {"", ".", "+", "-"}:
        return None

    try:
        number = float(text)
    except ValueError:
        return None
    return -number if negative else number


def parse_date(value, day_first=True):
    """Return a date for Excel serials, date objects and common text dates."""
    if value is None or value == "":
        return None
    if isinstance(value, _dt.datetime):
        return value.date()
    if isinstance(value, _dt.date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        serial = float(value)
        if 20000 <= serial <= 80000:  # plausible Excel date serial
            return (_dt.date(1899, 12, 30) + _dt.timedelta(days=int(serial)))
        return None

    text = to_ascii_digits(value).strip()
    if not text:
        return None
    text = text.split(" ")[0].split("T")[0]
    parts = re.split(r"[-/.\u066b]", text)
    if len(parts) != 3:
        return None
    try:
        numbers = [int(p) for p in parts if p.strip() != ""]
    except ValueError:
        return None
    if len(numbers) != 3:
        return None
    first, second, third = numbers
    if len(str(third)) == 4:  # d/m/Y or m/d/Y
        year, a, b = third, first, second
        month_first = second > 12
        if not month_first and first > 12:
            month_first = False
        elif not month_first and not day_first:
            month_first = True
        day, month = (a, b) if not month_first else (b, a)
    else:  # Y/m/d
        year, month, day = first, second, third
    try:
        return _dt.date(year, month, day)
    except ValueError:
        return None


ARABIC_MONTHS = {
    1: "يناير",
    2: "فبراير",
    3: "مارس",
    4: "أبريل",
    5: "مايو",
    6: "يونيو",
    7: "يوليو",
    8: "أغسطس",
    9: "سبتمبر",
    10: "أكتوبر",
    11: "نوفمبر",
    12: "ديسمبر",
}


def month_label(month_key):
    """'2026-11' -> 'نوفمبر 2026'."""
    if not month_key:
        return "بدون تاريخ"
    try:
        year, month = month_key.split("-")
        return f"{ARABIC_MONTHS[int(month)]} {year}"
    except (ValueError, KeyError):
        return month_key
