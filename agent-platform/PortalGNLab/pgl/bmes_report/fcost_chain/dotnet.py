"""Small .NET behaviours the F-COST port has to repeat exactly (ordinal ordering, char.IsDigit, ISOWeek,
double/decimal parsing, DateTime.Today)."""
from __future__ import annotations

import math
import re
import unicodedata
from datetime import date, timedelta
from decimal import Decimal
from typing import Any

# Patched by tests; the .NET code reads DateTime.Today.
_today_override: date | None = None


def today() -> date:
    return _today_override or date.today()


def ordkey(text: str) -> bytes:
    """StringComparer.Ordinal compares UTF-16 code units; this key sorts the same way."""
    return text.encode("utf-16-be", "surrogatepass")


def upper(text: str) -> str:
    """ToUpperInvariant / OrdinalIgnoreCase folding, char by char (no 'ß' -> 'SS' expansion)."""
    return "".join(c.upper() if len(c.upper()) == 1 else c for c in text)


def digits_of(text: str) -> str:
    """new string(text.Where(char.IsDigit)): Unicode decimal digits only."""
    return "".join(c for c in text if unicodedata.category(c) == "Nd")


def is_blank(text: str | None) -> bool:
    return text is None or text.strip() == ""


def finite(value: float | None) -> float | None:
    return value if value is not None and math.isfinite(value) else None


def fmt_n0(value: int) -> str:
    return f"{value:,}"


def iso_year_week(day: date) -> tuple[int, int]:
    iso = day.isocalendar()
    return iso[0], iso[1]


def weeks_in_year(year: int) -> int:
    return date(year, 12, 28).isocalendar()[1]


def iso_monday(year: int, week: int) -> date:
    return date.fromisocalendar(year, week, 1)


def add_months(day: date, months: int) -> date:
    index = day.year * 12 + (day.month - 1) + months
    year, month = divmod(index, 12)
    return date(year, month + 1, 1)


_DOUBLE_RE = re.compile(r"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$")
_THOUSANDS_RE = re.compile(r"^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d*)?([eE][+-]?\d+)?$|^[+-]?\.\d+([eE][+-]?\d+)?$")
_DOUBLE_SYMBOLS = {"NaN": math.nan, "Infinity": math.inf, "-Infinity": -math.inf, "+Infinity": math.inf}


def cell_text(value: Any) -> str:
    """JsonElement.ToString() / BmesToolRows.CellText for a decoded JSON value."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "True" if value else "False"
    return str(value)


def parse_double(value: Any) -> float | None:
    """double.TryParse(text, NumberStyles.Float, InvariantCulture); None when it fails."""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if text in _DOUBLE_SYMBOLS:
        return _DOUBLE_SYMBOLS[text]
    if _DOUBLE_RE.match(text):
        return float(text)
    return None


def parse_double_thousands(text: str) -> float | None:
    """double.TryParse(text, NumberStyles.Float | AllowThousands, InvariantCulture)."""
    text = text.strip()
    if text in _DOUBLE_SYMBOLS:
        return _DOUBLE_SYMBOLS[text]
    if _THOUSANDS_RE.match(text):
        return float(text.replace(",", ""))
    return None


def parse_decimal(text: str) -> Decimal:
    """decimal.TryParse(text, NumberStyles.Float, InvariantCulture) ?? 0m."""
    stripped = text.strip()
    if _DOUBLE_RE.match(stripped):
        return Decimal(stripped)
    return Decimal(0)
