"""Port of BmesReportProjection.FromFCost / FCostPeriodKey / PeriodBounds: F-COST period columns -> ReportPeriodDto JSON."""
from __future__ import annotations

from datetime import date, timedelta
from typing import Any

from .dotnet import add_months, digits_of, is_blank, iso_monday, weeks_in_year
from .models import KIND_DAY, KIND_MONTH, KIND_WEEK, FCostColumnMeta, FCostReport


def _null_if_empty(value: str) -> str | None:
    return None if is_blank(value) else value


def _period_digits(*values: str) -> str:
    for value in values:
        digits = digits_of(value or "")
        if len(digits) >= 6:
            return digits
    return ""


def fcost_period_key(column: FCostColumnMeta) -> str:
    digits = _period_digits(column.pdate, column.code)
    kind = column.kind
    if kind == KIND_DAY and len(digits) >= 8:
        return f"{digits[:4]}-{digits[4:6]}-{digits[6:8]}"
    if kind == KIND_WEEK and len(digits) >= 6:
        return "W:" + digits[:6]
    if kind == KIND_MONTH and len(digits) >= 6:
        return "M:" + digits[:6]
    return f"date:{column.index:02d}"


def _int(text: str) -> int | None:
    return int(text) if text and text.isascii() and text.isdigit() else None


def period_bounds(key: str, kind: str) -> tuple[date | None, date | None]:
    if kind == "date":
        try:
            if len(key) == 10 and key[4] == "-" and key[7] == "-":
                day = date(int(key[:4]), int(key[5:7]), int(key[8:10]))
                return day, day + timedelta(days=1)
        except ValueError:
            pass

    raw = key[2:] if len(key) > 2 and key[1] == ":" else key
    if kind == "month" and len(raw) >= 6:
        year, month = _int(raw[:4]), _int(raw[4:6])
        if year is not None and month is not None and 1 <= year <= 9999 and 1 <= month <= 12:
            start = date(year, month, 1)
            return start, add_months(start, 1)

    if kind == "week" and len(raw) >= 6:
        year, week = _int(raw[:4]), _int(raw[4:6])
        if year is not None and week is not None and 1 <= year <= 9999 and 1 <= week <= weeks_in_year(year):
            start = iso_monday(year, week)
            return start, start + timedelta(days=7)

    return None, None


def period_dto(
    key: str, kind: str, header: str, sort_order: int, source_index: int | None = None,
    source_code: str | None = None, source_pdate: str | None = None,
) -> dict[str, Any]:
    start, end = period_bounds(key, kind)
    return {
        "key": key,
        "kind": kind,
        "header": header,
        "sortOrder": sort_order,
        "startDate": start.isoformat() if start else None,
        "endDateExclusive": end.isoformat() if end else None,
        "sourceIndex": source_index,
        "sourceCode": source_code,
        "sourcePDate": source_pdate,
    }


def from_fcost(report: FCostReport) -> list[dict[str, Any]]:
    """BmesReportProjection.FromFCost: one ReportPeriodDto per report column (SourceIndex = column position)."""
    kinds = {KIND_DAY: "date", KIND_WEEK: "week", KIND_MONTH: "month"}
    periods = []
    for index, column in enumerate(report.columns):
        periods.append(period_dto(
            key=fcost_period_key(column),
            kind=kinds.get(column.kind, "date"),
            header=column.header,
            sort_order=index,
            source_index=index,
            source_code=_null_if_empty(column.code),
            source_pdate=_null_if_empty(column.pdate),
        ))
    return periods
