"""F-COST dataset and KPI tab of the BMES Report (port of the .NET F-COST chain).

Entry point: build(request, client, trend, progress) -> FCostChainResult. C# sources it ports:
BmesFCostReportCalculationService (CalculateAsync / ProjectDataset), BmesKpiReportCalculationService,
BmesReportProjection (FromFCost), FCostService.BackfillRawAsync, FCostReportService.GenerateRawRangeReportAsync,
FCostCorePartsService (BackfillAsync / KPI snapshot), BmesFcostActualService (view V raw breakdown),
BmesGateway.MES072400 / MES072410 / MES050027 and BmesToolRows, and the F-COST / KPI part of
BmesReportOrchestrator (core-parts and IPG source loading, KPI warnings).

Data comes only from ToolClient.execute("AI_TOOL_00001", ...): view P (one call per day of the range), view G
(core parts, one call per query date: start, end and every 21 days back from end) and view V (raw material
breakdown, 7-period windows, weeks "W" and months "M"). The SQLite caches of the .NET app are not ported: raw
pulls and core-parts pulls live in memory for one build() call, so every call fetches and no day is "skipped".

Differences from the .NET app that cannot be removed on the AGENT server:
- IPG (MES050032) has no Tool, so it is always "unavailable": "[WARN] MES050032 KPI source is unavailable." is
  logged and the KPI warning "kpi-ipg-unavailable" is always raised; the IPG KPI lines are null.
- The raw breakdown has no unit prices / exchange rates (they came from an optional read-only BMES DB).
- trend is always passed by the Daily stage; BuildStandaloneNgRateTrendAsync is not ported (trend None = no NG rate,
  ppm 0, like the .NET code when that trend could not be built).
- "Starting F-COST and KPI source loading in parallel." is logged by the orchestrator, not here. The .NET code runs
  the core-parts / IPG loading concurrently with the F-COST calculation; build() runs them one after the other
  (core parts, IPG, then F-COST), so the log lines of the three never interleave.

Settings read from request.settings (the keys are the .NET AppSettings keys read through WebRepository.GetSetting;
a missing or empty value means the default; numbers may be given as numbers or as text):
  FCostWeeklyReport:BaselineRate      float  default 6.12          -> targetDefectRate.defaultBaselineRatePercent
  FCostWeeklyReport:FirstTargetRate   float  default 2.0           -> defaultTargetRatePercent[0]
  FCostWeeklyReport:SecondTargetRate  float  default 0.7           -> defaultTargetRatePercent[1]
  FCostWeeklyReport:ActionItems       text   default "목표불량률 모델 정렬 161016, X526/626 기본값 T/F 체크"
                                              (one action item per line, blank lines dropped)
  FCostWeeklyReport:ModelTargetRates  JSON object {"<mid material>": target ppm} (text or dict); default none;
                                              invalid JSON or a non-number value means no targets
Fixed in the .NET code and kept: plant GN / 3200, live window 7 days, end date clamped to today.
"""
from __future__ import annotations

from datetime import timedelta

from pgl.bmes_report.contracts import STAGE_FCOST, FCostChainResult, NgRateTrend, ProgressFn
from pgl.models import ReportRequest
from pgl.tool_client import ToolClient

from . import core_parts, dataset, kpi, raw_breakdown, report as report_module
from .dotnet import today

LIVE_WINDOW_DAYS = 7


def build(
    request: ReportRequest, client: ToolClient, trend: NgRateTrend | None, progress: ProgressFn
) -> FCostChainResult:
    def log(message: str) -> None:
        progress(STAGE_FCOST, message)

    start = request.start_date
    end = request.end_date
    current = today()
    query_date = end if end <= current else current  # orchestrator: queryDate
    if end > current:
        end = current
    if start > end:
        raise ValueError("F-COST report start date must be before or equal to end date.")

    # Orchestrator: KPI sources first (core parts, then IPG), neither is fatal.
    core = core_parts.load_kpi_range(client, start, query_date, log)
    log("[WARN] MES050032 KPI source is unavailable.")

    log(
        f"Preparing RAW cache. Days before {(end - timedelta(days=LIVE_WINDOW_DAYS) + timedelta(days=1)).isoformat()} "
        f"come from the cache; the last {LIVE_WINDOW_DAYS} days (through {end.isoformat()}) are live from BMES."
    )
    pulls, backfill = report_module.backfill_raw(client, start, end, log)
    log(
        f"RAW cache completed with {backfill.failed_days:,} failed day(s). Building report from available data..."
        if backfill.failed_days > 0
        else "RAW cache ready. Building report..."
    )
    report = report_module.generate_range_report(pulls, start, end, request.groups, log)

    fcost_warnings: list[dict] = []
    raw = raw_breakdown.load_raw_breakdown(client, report, request.groups, log, fcost_warnings)

    if trend is not None:
        log("Reusing Daily NG Rate trend summary.")

    fcost_dataset = dataset.project_dataset(report, trend, request.groups, raw, request.settings)
    period_values = dataset.kpi_period_values(report, fcost_dataset)
    log(f"Report ready: {start.isoformat()} - {end.isoformat()}.")

    kpi_warnings: list[dict] = []
    kpi_tab = kpi.calculate(report, period_values, core, kpi_warnings)
    return FCostChainResult(
        fcost_dataset=fcost_dataset,
        kpi_tab=kpi_tab,
        fcost_warnings=fcost_warnings,
        kpi_warnings=kpi_warnings,
    )
