"""Boundaries between the parts of the BMES Report port.

The report is built by pgl.bmes_report.orchestrator (port of BmesReportOrchestrator.cs) from two
independent chains, each a port of the .NET services listed on its entry point:

- pgl.bmes_report.ngrate_chain.build(request, client, progress) -> NgRateChainResult
  Daily, 원인 비중 (cause-monthly) and Weekly tabs.
- pgl.bmes_report.fcost_chain.build(request, client, trend, progress) -> FCostChainResult
  F-COST dataset and KPI tab.

Tab data are plain dicts with exactly the JSON the .NET app writes for the same DTO
(BmesReportJson.SerializerOptions: camelCase property names, dictionary keys unchanged,
enums as camelCase strings, nulls kept). The React viewer (ClientApp/BmesReport) reads that
JSON, so a dict that matches the .NET output shows the same report.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable

# progress(stage, message): stage is one of STAGE_NAMES, message one log line.
ProgressFn = Callable[[str, str], None]

STAGE_DAILY = "Daily"
STAGE_CAUSE = "원인 비중"
STAGE_WEEKLY = "Weekly"
STAGE_FCOST = "F-COST"
STAGE_NAMES = [STAGE_DAILY, STAGE_CAUSE, STAGE_WEEKLY, STAGE_FCOST]


def model_key(group_name: str, material: str) -> str:
    """NgRateModeSupport.ModelKey."""
    return f"{group_name}::{material}"


@dataclass
class SummaryPivotRow:
    """NgRateReportService.SummaryPivotRow."""

    process_type: str
    ppm: dict[str, float]
    is_total: bool = False


@dataclass
class NgRateTrend:
    """The part of NgRateReportService.NgRateReport (Daily's TrendByMid) that F-COST reads.

    group_summary: group key (group name, or model_key(group, material)) -> summary rows by
    process type; the is_total row's ppm is keyed by the same period keys the .NET report uses.
    """

    group_summary: dict[str, list[SummaryPivotRow]] = field(default_factory=dict)
    # Free for the NG Rate chain to carry the full report object it built.
    report: Any = None


@dataclass
class NgRateChainResult:
    daily_tab: dict[str, Any]  # DailyTabDto JSON
    cause_monthly_tab: dict[str, Any]  # CauseMonthlyTabDto JSON
    weekly_tab: dict[str, Any]  # WeeklyTabDto JSON
    trend_by_mid: NgRateTrend


@dataclass
class FCostChainResult:
    fcost_dataset: dict[str, Any]  # FCostDatasetDto JSON (FCostTabDto.Dataset)
    kpi_tab: dict[str, Any]  # KpiTabDto JSON
    fcost_warnings: list[dict[str, Any]] = field(default_factory=list)  # ReportIssueDto JSON
    kpi_warnings: list[dict[str, Any]] = field(default_factory=list)  # ReportIssueDto JSON
