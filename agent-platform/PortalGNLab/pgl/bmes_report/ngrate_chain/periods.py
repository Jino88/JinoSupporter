"""Period keys, headers and period columns (NgRateReportService helpers + BmesReportProjection.FromNgRate)."""
from __future__ import annotations

import re
from datetime import date, timedelta
from typing import NamedTuple

_DATE_TEXT = re.compile(r"^\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$")


class PeriodColumn(NamedTuple):
    key: str
    header: str


def parse_date(text: str | None) -> date | None:
    """DateTime.TryParse for the date texts the NG rows carry (yyyy-MM-dd, optional time part)."""
    match = _DATE_TEXT.match(text or "")
    if not match:
        return None
    try:
        return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
    except ValueError:
        return None


def iso(day: date) -> str:
    return day.isoformat()


def week_of_year(day: date) -> int:
    """Calendar.GetWeekOfYear(CalendarWeekRule.FirstDay, DayOfWeek.Monday): week 1 holds Jan 1."""
    offset = date(day.year, 1, 1).weekday()  # Monday = 0
    return (day.timetuple().tm_yday - 1 + offset) // 7 + 1


def get_week_key(text: str | None) -> str:
    day = parse_date(text)
    if day is None:
        return ""
    return f"W:{day.year:04d}{week_of_year(day):02d}"


def get_month_key(text: str | None) -> str:
    day = parse_date(text)
    if day is None:
        return ""
    return f"M:{day.year:04d}{day.month:02d}"


def format_week_header(key: str) -> str:
    raw = key[2:] if key.startswith("W:") else key
    if len(raw) >= 6 and raw[4:].lstrip("+-").isdigit():
        return "W" + str(int(raw[4:]))
    return key


def format_month_header(key: str) -> str:
    raw = key[2:] if key.startswith("M:") else key
    if len(raw) >= 6 and raw[4:].lstrip("+-").isdigit():
        return "M" + str(int(raw[4:]))
    return key


def format_date_header(text: str) -> str:
    day = parse_date(text)
    if day is not None:
        return f"{day.month:02d}/{day.day:02d}"
    return text[-5:] if len(text) >= 5 else text


def expand_period_for_week_and_month(start: date | None, end: date | None) -> tuple[date, date] | None:
    """ExpandPeriodForWeekAndMonth: widen [start, end] to whole weeks and months; end is exclusive."""
    if start is None or end is None or end < start:
        return None
    first_week = get_week_key(iso(start))
    week_start = start
    while week_start > date.min and get_week_key(iso(week_start - timedelta(days=1))) == first_week:
        week_start -= timedelta(days=1)
    last_week = get_week_key(iso(end))
    week_end = end
    while week_end < date.max and get_week_key(iso(week_end + timedelta(days=1))) == last_week:
        week_end += timedelta(days=1)
    month_start = date(start.year, start.month, 1)
    next_month = date(end.year + (end.month == 12), end.month % 12 + 1, 1)
    month_end = next_month - timedelta(days=1)
    return (min(week_start, month_start), max(week_end, month_end) + timedelta(days=1))


def build_requested_period_columns(
    start: date | None, end: date | None
) -> tuple[list[PeriodColumn], list[PeriodColumn], list[PeriodColumn]] | None:
    """BuildRequestedPeriodColumns: date / week / month columns (newest first) for a requested range."""
    if start is None or end is None or end < start:
        return None
    dates = [start + timedelta(days=i) for i in range((end - start).days + 1)]
    date_cols = [PeriodColumn(iso(d), f"{d.month:02d}/{d.day:02d}") for d in sorted(dates, reverse=True)]
    week_keys = sorted({k for k in (get_week_key(iso(d)) for d in dates) if k}, reverse=True)
    month_keys = sorted({k for k in (get_month_key(iso(d)) for d in dates) if k}, reverse=True)
    return (
        date_cols,
        [PeriodColumn(k, format_week_header(k)) for k in week_keys],
        [PeriodColumn(k, format_month_header(k)) for k in month_keys],
    )


def cols_from_keys(keys, header_of) -> list[PeriodColumn]:
    """Distinct keys, newest first (OrderByDescending on the key text)."""
    return [PeriodColumn(k, header_of(k)) for k in sorted(set(keys), reverse=True)]


# ── BmesReportProjection.FromNgRate / PeriodBounds ───────────────────────────────


def _iso_weeks_in_year(year: int) -> int:
    return date(year, 12, 28).isocalendar()[1]


def _period_bounds(key: str, kind: str) -> tuple[str | None, str | None]:
    if kind == "date":
        day = None
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", key):
            try:
                day = date.fromisoformat(key)
            except ValueError:
                day = None
        if day is not None:
            return iso(day), iso(day + timedelta(days=1))

    raw = key[2:] if len(key) > 2 and key[1] == ":" else key
    if kind == "month" and len(raw) >= 6 and raw[:4].isdigit() and raw[4:6].isdigit():
        year, month = int(raw[:4]), int(raw[4:6])
        if 1 <= year <= 9999 and 1 <= month <= 12:
            start = date(year, month, 1)
            end = date(year + (month == 12), month % 12 + 1, 1)
            return iso(start), iso(end)

    if kind == "week" and len(raw) >= 6 and raw[:4].isdigit() and raw[4:6].isdigit():
        year, week = int(raw[:4]), int(raw[4:6])
        # The key's week number is the FirstDay/Monday rule, the bounds below are ISO weeks —
        # the .NET code mixes them too, so a W:YYYY53 key (no ISO week 53) has no bounds.
        if 1 <= year <= 9999 and 1 <= week <= _iso_weeks_in_year(year):
            monday = date.fromisocalendar(year, week, 1)
            return iso(monday), iso(monday + timedelta(days=7))

    return None, None


def period_dtos(date_cols, week_cols, month_cols, include_dates: bool = True) -> list[dict]:
    """BmesReportProjection.FromNgRate → list of ReportPeriodDto JSON."""
    result: list[dict] = []
    sort_order = 0
    for kind, cols in (("date", date_cols if include_dates else []), ("week", week_cols), ("month", month_cols)):
        for col in cols:
            start, end = _period_bounds(col.key, kind)
            result.append({
                "key": col.key,
                "kind": kind,
                "header": col.header,
                "sortOrder": sort_order,
                "startDate": start,
                "endDateExclusive": end,
                "sourceIndex": None,
                "sourceCode": None,
                "sourcePDate": None,
            })
            sort_order += 1
    return result
