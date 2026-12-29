"""Parse messy dates, currency strings, and quantities."""

from __future__ import annotations

import math
import re
from datetime import date, datetime
from typing import Any

DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%m/%d/%Y",
    "%m/%d/%y",
    "%d-%b-%Y",
    "%d-%b-%y",
    "%d-%B-%Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%b %d %Y",
    "%d %b %Y",
    "%d %B %Y",
)

_CURRENCY_CLEAN = re.compile(r"[^\d.\-]")


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    if isinstance(value, str) and not value.strip():
        return True
    return False


def parse_date(value: Any) -> date | None:
    if is_blank(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Excel serial dates occasionally arrive as numbers when a sheet is messy.
        try:
            parsed = datetime.fromordinal(datetime(1899, 12, 30).toordinal() + int(value))
            return parsed.date()
        except (OverflowError, ValueError):
            return None

    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_currency(value: Any) -> float | None:
    if is_blank(value):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and math.isnan(value):
            return None
        return float(value)

    text = str(value).strip()
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    if text.startswith("-"):
        negative = True
        text = text[1:].strip()

    cleaned = _CURRENCY_CLEAN.sub("", text.replace(",", ""))
    if cleaned in {"", ".", "-", "-."}:
        return None
    try:
        number = float(cleaned)
    except ValueError:
        return None
    return -number if negative else number


def parse_quantity(value: Any) -> float | None:
    number = parse_currency(value)
    if number is None:
        return None
    return number


def normalize_text(value: Any) -> str:
    if is_blank(value):
        return ""
    return " ".join(str(value).strip().split())
