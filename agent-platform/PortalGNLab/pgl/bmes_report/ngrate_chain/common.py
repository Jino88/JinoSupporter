"""Small helpers shared by the NG Rate chain (ports of the C# static helpers it calls)."""
from __future__ import annotations

import math
import re
import unicodedata

_WS_RUN = re.compile(r"\s{2,}")
_NUMBER = re.compile(r"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$")


def normalize_text(text: str | None) -> str:
    """NgRateService.NormalizeText / NgRateReportService.NormalizeText."""
    if text is None or text.strip() == "":
        return ""
    text = text.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    text = text.replace("‘", "'").replace("’", "'").replace("“", '"').replace("”", '"')
    text = text.replace("'", " ").replace('"', " ").replace("~", " ")
    text = text.replace("[", "").replace("]", "_").replace("+", " ")
    text = _WS_RUN.sub(" ", text)
    return text.strip()


def parse_qty(text: str | None) -> float:
    """double.TryParse(text, NumberStyles.Any, InvariantCulture) with 0 on failure.

    Thousands commas and surrounding blanks are accepted, like NumberStyles.Any; currency and
    parenthesis forms (never present in the NG columns) are not.
    """
    if text is None:
        return 0.0
    cleaned = text.strip().replace(",", "")
    if not _NUMBER.match(cleaned):
        return 0.0
    return float(cleaned)


def format_double(value: float) -> str:
    """double.ToString(InvariantCulture) for the values this chain writes back (summed NG quantities)."""
    if math.isfinite(value) and value == int(value) and abs(value) < 1e15:
        return str(int(value))
    return repr(value)


def nsum(values) -> float:
    """Left-to-right double sum, like LINQ Sum (Python 3.12+ sum() compensates and would differ)."""
    total = 0.0
    for value in values:
        total += value
    return total


def calc_ppm(input_qty: float, ng_qty: float) -> float:
    """NgRateReportService.CalcPpm: round(ng / input * 1e6) (half to even), 0 when input <= 0."""
    if input_qty <= 0:
        return 0.0
    return float(round((ng_qty / input_qty) * 1_000_000))


def n0(value: int) -> str:
    """C# {value:N0} for the invariant/en/ko cultures."""
    return f"{value:,}"


def finite(value: float) -> float | None:
    """BmesReportProjection.Finite."""
    return value if math.isfinite(value) else None


def positive_or_null(value: float) -> float | None:
    """BmesReportProjection.PositiveOrNull."""
    return value if value > 0 and math.isfinite(value) else None


def process_type_order(process_type: str) -> int:
    """NgRateReportService.ProcessTypeOrder."""
    if process_type == "SUB":
        return 1
    if process_type == "MAIN":
        return 2
    if process_type == "FUNCTION":
        return 3
    if process_type == "VISUAL":
        return 4
    return 1 if process_type.startswith("SUB") else 5


def culture_key(text: str):
    """Sort key approximating .NET's default (culture-aware) string comparer.

    Used only where the C# code orders strings without StringComparer.Ordinal (the ThenBy on
    process types of the non-weighted group summary). Primary order: punctuation < digits <
    letters, case ignored; ties: lower case before upper case. Exact for the ASCII process types
    the routing table holds; the real comparer also folds accents, which never occur there.
    """
    primary = []
    tertiary = []
    for ch in text:
        category = unicodedata.category(ch)
        if category[0] == "L":
            klass = 2
        elif category == "Nd":
            klass = 1
        else:
            klass = 0
        primary.append((klass, ch.lower()))
        tertiary.append(ch.isupper())
    return (primary, tertiary)


def normalize_key(value: str | None) -> str:
    """BmesCauseMonthlyCalculationService.Normalize: upper-case letters and digits only."""
    result = []
    for ch in (value or "").upper():
        category = unicodedata.category(ch)
        if category[0] == "L" or category == "Nd":
            result.append(ch)
    return "".join(result)


def null_if_blank(value: str | None) -> str | None:
    return None if value is None or value.strip() == "" else value
