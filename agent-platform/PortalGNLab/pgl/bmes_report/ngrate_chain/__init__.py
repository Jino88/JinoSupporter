"""NG Rate chain of the BMES report: Daily, 원인 비중 (cause share) and Weekly tabs.

Port of BmesDailyReportCalculationService, BmesCauseMonthlyCalculationService and
BmesWeeklyReportCalculationService with the NgRateService / NgRateReportService / HierReportBuilder
code they call. Entry point: build(request, client, progress).

Data: only ToolClient.execute("AI_TOOL_00055", {ZTYPE: "S", WERKS, FRDAT, STDAT}) per plant, in
windows of at most MAX_PERIOD_MONTHS months (BmesGateway.FetchNgRecordsAsync). The SQLite NgRateCache
is not ported: every day of the request is fetched and the rows live in memory for this one build.

Settings read from ReportRequest.settings (the .NET NgRateSettingsService values; a missing key
uses the .NET default):

    "plants"      list[str]  plants to fetch, one Tool call per plant and window.
                             .NET default: ["3200", "3220"] (NgRateService.FetchAndSaveAsync).
    "routingRows" list[dict] the RoutingTable of the settings DB: {"modelName", "processCode",
                             "processName", "processType"} — maps (model, process code, process name)
                             to a ProcessType. .NET default: no rows (every ProcessType empty).
    "reasonRows"  list[dict] the ReasonTable: {"processName", "ngName", "reason"} — maps a
                             (process, NG name) to its Reason. .NET default: no rows (every row "Other").

Weekly targets / display modes come from ReportRequest.weekly_form_settings, keyed like the .NET
dictionary ("weekly:model:<group>::<material>").

Output: daily_tab / cause_monthly_tab / weekly_tab are the JSON the .NET BmesReportJson writes for
DailyTabDto / CauseMonthlyTabDto / WeeklyTabDto (camelCase, dictionary keys unchanged, nulls kept).
trend_by_mid.group_summary is the group summary of the Daily hierarchy report (TrendByMid) that
F-COST reads; trend_by_mid.report carries the NgRateReport object.

Not ported (no tab reads them): Top10 process / NG, Input and NG quantity tables, the Routing /
Reason table server pull and the credentials check (the signed-in person's ToolClient replaces it).
"""
from __future__ import annotations

from typing import Callable

from ...models import ReportRequest
from ...tool_client import ToolClient
from ..contracts import (
    STAGE_DAILY,
    STAGE_WEEKLY,
    NgRateChainResult,
    NgRateTrend,
    ProgressFn,
)
from . import cause, daily, weekly
from .fetch import fetch_data_set
from .hierarchy import build_hier_reports


def _validate(request: ReportRequest) -> list[str]:
    """BmesDailyReportCalculationService.ValidateRequest; returns the distinct LineShifts."""
    if request.end_date < request.start_date:
        raise ValueError("End date must be on or after start date.")
    if not request.groups:
        raise ValueError("At least one model group must be selected.")
    line_shifts: list[str] = []
    seen: set[str] = set()
    any_line_shift = False
    for group in request.groups:
        for mid in group.mid_groups:
            for line_shift in mid.line_shifts:
                any_line_shift = True
                text = line_shift.strip() if line_shift else ""
                if text and text not in seen:
                    seen.add(text)
                    line_shifts.append(text)
    if not any_line_shift:
        raise ValueError("The selected groups do not contain a LineShift.")
    return line_shifts


def build(request: ReportRequest, client: ToolClient, progress: ProgressFn) -> NgRateChainResult:
    """Run the Daily → 원인 비중 → Weekly stages and return the three tabs plus TrendByMid."""
    selected_line_shifts = _validate(request)

    def stage(name: str) -> Callable[[str], None]:
        return lambda message: progress(name, message)

    # ── Daily ──────────────────────────────────────────────────────────────────
    log = stage(STAGE_DAILY)
    log(f"Fetching data: {request.start_date:%Y-%m-%d} ~ {request.end_date:%Y-%m-%d}")
    ds = fetch_data_set(
        client, request.start_date, request.end_date, selected_line_shifts, request.settings, log
    )
    if ds is None:
        raise RuntimeError("Daily data fetch or save failed.")
    log(f"Using NG data: {ds.handle}")
    hier = build_hier_reports(ds, request.groups, log, include_mid_detail_report=True)
    if not hier.has_data or hier.by_group is None or hier.by_mid is None:
        raise RuntimeError("Daily hierarchy did not produce data for the selected groups.")
    daily_tab = daily.project(hier, request.groups)
    # The legacy callback handed the group summary to F-COST for its group-key trend lookup.
    trend = NgRateTrend(group_summary=hier.by_group.group_summary, report=hier.by_group)

    # ── 원인 비중 (the .NET stage logs nothing) ──────────────────────────────────
    cause_tab = cause.calculate(request.groups, hier)

    # ── Weekly ─────────────────────────────────────────────────────────────────
    weekly_tab = weekly.calculate(
        request.groups,
        request.start_date,
        request.end_date,
        hier,
        ds,
        request.weekly_form_settings,
        stage(STAGE_WEEKLY),
    )

    return NgRateChainResult(
        daily_tab=daily_tab,
        cause_monthly_tab=cause_tab,
        weekly_tab=weekly_tab,
        trend_by_mid=trend,
    )

