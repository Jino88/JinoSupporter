"""Daily tab (port of BmesDailyReportCalculationService.Project → DailyTabDto JSON)."""
from __future__ import annotations

from typing import Any

from ...models import ModelGroupRecord
from ..contracts import model_key
from .common import finite, null_if_blank, nsum
from .hierarchy import HierReports
from .periods import period_dtos
from .report import NgRateReport


def report_periods(report: NgRateReport, include_dates: bool = True) -> list[dict[str, Any]]:
    """BmesReportProjection.FromNgRate."""
    return period_dtos(report.date_cols, report.week_cols, report.month_cols, include_dates)


def period_map(periods: list[dict[str, Any]], values: dict[str, float] | None) -> dict[str, float | None]:
    """PeriodMap: the value of every period key, null when the report has none."""
    return {
        p["key"]: (finite(values[p["key"]]) if values is not None and p["key"] in values else None)
        for p in periods
    }


def _total_ppm(report: NgRateReport, key: str) -> dict[str, float] | None:
    for row in report.group_summary.get(key) or []:
        if row.is_total:
            return row.ppm
    return None


def _ppm_map(report: NgRateReport, key: str, periods) -> dict[str, float | None]:
    return period_map(periods, _total_ppm(report, key))


def _project_reason_rows(report: NgRateReport, key: str, periods) -> list[dict[str, Any]]:
    sections: dict[str, list] = {}
    for row in report.reason_rows:
        if not row.is_total:
            sections.setdefault(row.reason, []).append(row)

    result: list[dict[str, Any]] = []
    section_ordinal = 0
    for reason in sorted(sections):  # StringComparer.Ordinal
        details: list[dict[str, Any]] = []
        rank = 0
        for row in sections[reason]:
            group = next((g for g in row.groups if g.group_name == key), None)
            if group is None:
                continue
            ppm = period_map(periods, group.ppm)
            if not any(v is not None and v > 0 for v in ppm.values()):
                continue
            parent_id = f"R::{key}::{section_ordinal}"
            rank += 1
            details.append({
                "rowId": f"{parent_id}::{rank}",
                "parentRowId": parent_id,
                "reason": reason,
                "rank": rank,
                "isTotal": False,
                "processType": null_if_blank(row.process_type),
                "processName": null_if_blank(row.process_name),
                "ngName": null_if_blank(row.ng_name),
                "ppmByPeriod": ppm,
            })
        if not details:
            continue

        total_row_id = f"R::{key}::{section_ordinal}"
        section_ordinal += 1
        result.append({
            "rowId": total_row_id,
            "parentRowId": None,
            "reason": reason,
            "rank": None,
            "isTotal": True,
            "processType": None,
            "processName": "Total",
            "ngName": None,
            "ppmByPeriod": {
                p["key"]: finite(nsum((d["ppmByPeriod"].get(p["key"]) or 0) for d in details))
                for p in periods
            },
        })
        result.extend(details)
    return result


def project(hier: HierReports, groups: list[ModelGroupRecord]) -> dict[str, Any]:
    """DailyTabDto JSON for the selected groups."""
    if hier.by_group is None:
        raise RuntimeError("Daily group report is missing.")
    if hier.by_mid is None:
        raise RuntimeError("Daily model report is missing.")
    report, by_mid = hier.by_group, hier.by_mid
    periods = report_periods(report)
    summary_rows: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []

    def summary_row(**fields) -> dict[str, Any]:
        row = {
            "rowId": "", "parentRowId": None, "depth": 0, "level": "", "groupName": None, "modelName": None,
            "display": "", "processType": None, "inputByPeriod": {}, "ngByPeriod": {}, "ppmByPeriod": {},
        }
        row.update(fields)
        return row

    for group in groups:
        group_row_id = "G::" + group.name
        summary_rows.append(summary_row(
            rowId=group_row_id, depth=0, level="group", groupName=group.name, display=group.name,
            ppmByPeriod=_ppm_map(report, group.name, periods),
        ))
        for mid in group.mid_groups:
            if mid.material.strip() == "" or not mid.line_shifts:
                continue
            key = model_key(group.name, mid.material)
            model_row_id = "M::" + key
            summary_rows.append(summary_row(
                rowId=model_row_id, parentRowId=group_row_id, depth=1, level="model",
                groupName=group.name, modelName=mid.material, display=mid.material,
                ppmByPeriod=_ppm_map(by_mid, key, periods),
            ))
            process_rows = [r for r in (by_mid.group_summary.get(key) or []) if not r.is_total]
            for ordinal, process in enumerate(sorted(process_rows, key=lambda r: r.process_type)):
                summary_rows.append(summary_row(
                    rowId=f"PT::{key}::{ordinal}", parentRowId=model_row_id, depth=2, level="process-type",
                    groupName=group.name, modelName=mid.material, display=process.process_type,
                    processType=process.process_type, ppmByPeriod=period_map(periods, process.ppm),
                ))
            sections.append({
                "id": key,
                "groupName": group.name,
                "modelName": mid.material,
                "lineShiftCount": len(mid.line_shifts),
                "reasonRows": _project_reason_rows(by_mid, key, periods),
            })

    return {
        "periods": periods,
        "summaryRows": summary_rows,
        "modelSections": sections,
        "referenceDatePeriodKey": next((p["key"] for p in periods if p["kind"] == "date"), None),
    }
