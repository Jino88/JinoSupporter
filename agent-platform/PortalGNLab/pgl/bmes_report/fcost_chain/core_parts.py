"""Core-parts KPI source (MES072410, AI_TOOL_00001 view G). Port of FCostCorePartsService.BackfillAsync
(queryIntervalDays: 21), GetKpiRangeSnapshot / ReadKpiSnapshot and BuildKpiSnapshot, with the SQLite store replaced
by an in-memory dict for the one report run (nothing is ever "already OK", so no day is skipped)."""
from __future__ import annotations

from datetime import date, timedelta
from typing import Callable

from . import gateway
from .dotnet import is_blank, ordkey, upper
from .models import (
    CorePartsColumn,
    CorePartsKpiPeriod,
    CorePartsKpiSnapshot,
    CorePartsParseResult,
    CorePartsRow,
)
from pgl.tool_client import ToolClient

Log = Callable[[str], None]


def build_query_dates(start: date, end: date, interval_days: int) -> list[date]:
    if interval_days == 1:
        return [start + timedelta(days=offset) for offset in range((end - start).days + 1)]
    dates = {start, end}
    cursor = end
    while cursor > start:
        dates.add(cursor)
        cursor -= timedelta(days=interval_days)
    return sorted(dates)


def _total_marker_priority(row: CorePartsRow) -> int:
    for text in (row.faccotx, row.cptyptx, row.facco, row.cptyp):
        normalized = text.strip()
        if upper(normalized) == "TOTAL" or normalized in ("합계", "전체"):
            return 2
    flag = row.ztote.strip()
    if flag == "" or upper(flag) in ("0", "N", "NO", "FALSE"):
        return 0
    return 1


def build_kpi_snapshot(query_date: date, parsed: CorePartsParseResult) -> CorePartsKpiSnapshot:
    anchors = [(i, row, _total_marker_priority(row)) for i, row in enumerate(parsed.rows) if upper(row.ztype) == "INAMT"]
    marked = sorted((a for a in anchors if a[2] > 0), key=lambda a: (-a[2], a[0]))
    selected = marked[0] if marked else (anchors[0] if len(anchors) == 1 else None)

    cost_row: CorePartsRow | None = None
    rate_row: CorePartsRow | None = None
    if selected is not None:
        for index in range(selected[0] + 1, len(parsed.rows)):
            row = parsed.rows[index]
            if upper(row.ztype) == "INAMT":
                break
            if cost_row is None and upper(row.ztype) == "FCOST":
                cost_row = row
            elif rate_row is None and upper(row.ztype) == "FRATE":
                rate_row = row

    periods = [
        CorePartsKpiPeriod(
            c.col_index, c.code, c.header, c.pdate, c.kind,
            cost_row.get_col(c.col_index) if cost_row is not None else None,
            rate_row.get_col(c.col_index) if rate_row is not None else None,
        )
        for c in sorted(parsed.columns, key=lambda c: c.col_index)
    ]
    return CorePartsKpiSnapshot(query_date, periods)


def _period_identity(period: CorePartsKpiPeriod) -> str:
    code = period.pdate if not is_blank(period.pdate) else period.code if not is_blank(period.code) else period.header
    return period.kind + "|" + code


def load_kpi_range(
    client: ToolClient, start: date, end: date, log: Log
) -> CorePartsKpiSnapshot | None:
    """The orchestrator's LoadCorePartsAsync (without the DB): pull, then read the range snapshot.

    Raises nothing the orchestrator would not catch: every failure is turned into the same "[WARN]" log and None."""
    try:
        if start > end:
            raise ValueError("Start date must be before or equal to end date.")
        query_dates = build_query_dates(start, end, 21)
        total_days = len(query_dates)
        pulls: dict[str, CorePartsParseResult] = {}
        failed_days = 0

        for ordinal, day in enumerate(query_dates, start=1):
            try:
                log(f"[{ordinal}/{total_days}] {day.isoformat()}: fetch")
                parsed = gateway.fetch_core_parts(client, day)
                pulls[day.isoformat()] = parsed
                log(f"{day.isoformat()}: saved {len(parsed.rows):,} rows")
            except Exception as ex:
                failed_days += 1
                log(f"[WARN] {day.isoformat()}: {ex}")

        snapshot = _range_snapshot(pulls, start, end)
        if failed_days > 0 or snapshot is None:
            log("[WARN] MES072410 KPI snapshot is unavailable.")
        return snapshot
    except Exception:
        log("[WARN] MES072410 KPI source is unavailable.")
        return None


def _range_snapshot(pulls: dict[str, CorePartsParseResult], start: date, end: date) -> CorePartsKpiSnapshot | None:
    by_identity: dict[str, CorePartsKpiPeriod] = {}
    latest: date | None = None
    for iso in sorted(pulls):
        if not start.isoformat() <= iso <= end.isoformat():
            continue
        parsed = pulls[iso]
        if not parsed.columns or not parsed.rows:  # the SQL needs both a column and a row for the date
            continue
        stored = date.fromisoformat(iso)
        snapshot = build_kpi_snapshot(stored, parsed)
        latest = stored
        for period in snapshot.periods:
            by_identity[upper(_period_identity(period))] = period  # a later pull replaces a partial period
    if latest is None:
        return None
    ordered = sorted(by_identity.values(), key=lambda p: (ordkey(p.kind), ordkey(p.pdate), p.col_index))
    return CorePartsKpiSnapshot(latest, ordered)
