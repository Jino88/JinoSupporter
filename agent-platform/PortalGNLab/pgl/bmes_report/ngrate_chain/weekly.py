"""Weekly tab — port of BmesWeeklyReportCalculationService (CalculateAsync + Project → WeeklyTabDto JSON)."""
from __future__ import annotations

from datetime import date
from typing import Any, Callable

from ...models import ModelGroupRecord, SubGroupRecord, WeeklyReportFormSettingRecord
from ..contracts import model_key
from .common import finite, positive_or_null
from .daily import period_map, report_periods
from .hierarchy import (
    HierPpmLookup,
    HierReports,
    build_group_mappings,
    sub_group_key_of,
    sub_leaf_key_of,
)
from .fetch import NgRateDataSet
from .report import (
    Log,
    LineShiftNgDetail,
    LineShiftNgReport,
    compute_grouped_ng_details,
    compute_line_shift_ng_details,
)

# The .NET code looks the baseline up with the bare month text, not the "M:202512" period key,
# so the lookup never matches and every BaselinePpm is null. Kept as is (a comparison target).
BASELINE_MONTH_KEY = "202512"


def _map(periods, value_of: Callable[[str], float]) -> dict[str, float | None]:
    return {p["key"]: finite(value_of(p["key"])) for p in periods}


def _latest_ppm(periods, value_of: Callable[[str], float]) -> float:
    for p in periods:
        if p["kind"] != "week":
            continue
        value = value_of(p["key"])
        if value > 0:
            return value
    return 0.0


def _achievement(target: float | None, actual: float) -> float | None:
    return finite(target / actual * 100.0) if target is not None and target > 0 and actual > 0 else None


def _target_row(**fields) -> dict[str, Any]:
    row = {
        "rowId": "", "parentRowId": None, "display": "", "rowKind": "", "depth": 0, "isLineShift": False,
        "baselinePpm": None, "targetPpm": None, "achievementPercent": None, "ppmByPeriod": {},
    }
    row.update(fields)
    return row


def _emit_sub_rows(
    group_name: str, material: str, sub: SubGroupRecord, parent_path: str, depth: int, parent_row_id: str | None,
    periods, lookup: HierPpmLookup, rows: list[dict[str, Any]],
) -> None:
    node_name = sub.name or ""
    path = parent_path if node_name == "" else (node_name if parent_path == "" else parent_path + "::" + node_name)
    current_parent = parent_row_id

    if node_name != "" and sub.all_line_shifts():
        top = depth <= 1
        group_key = sub_group_key_of(group_name, material, sub) if top else sub_leaf_key_of(group_name, material, path)
        row_id = ("S1::" if top else f"S{depth}::") + group_key
        value_of = (lambda key: lookup.sub1(group_key, key)) if top else (lambda key: lookup.sub2(group_key, key))
        rows.append(_target_row(
            rowId=row_id,
            parentRowId=parent_row_id,
            display=node_name,
            rowKind="b-group" if top else "line-group",
            depth=depth,
            baselinePpm=positive_or_null(value_of(BASELINE_MONTH_KEY)),
            ppmByPeriod=_map(periods, value_of),
        ))
        current_parent = row_id
        for line_shift in sub.line_shifts:
            if line_shift.strip() == "":
                continue
            rows.append(_target_row(
                rowId=f"LS::{row_id}::{line_shift}",
                parentRowId=row_id,
                display=line_shift,
                rowKind="shift-group",
                depth=depth + 1,
                isLineShift=True,
                baselinePpm=positive_or_null(lookup.ls(line_shift, BASELINE_MONTH_KEY)),
                ppmByPeriod=_map(periods, lambda key, ls=line_shift: lookup.ls(ls, key)),
            ))

    child_depth = depth if node_name == "" else depth + 1
    for child in sub.sub_groups:
        _emit_sub_rows(group_name, material, child, path, child_depth, current_parent, periods, lookup, rows)


def _build_target_rows(groups, periods, lookup: HierPpmLookup, settings) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for group in groups:
        for mid in group.mid_groups:
            if mid.material.strip() == "" or not mid.line_shifts:
                continue
            key = model_key(group.name, mid.material)
            setting: WeeklyReportFormSettingRecord | None = settings.get("weekly:model:" + key)
            use_b_group = setting is None or setting.display_mode.lower() != "group"
            use_b_group = use_b_group and any(
                s.name.strip() != "" and s.all_line_shifts() for s in mid.sub_groups
            )
            if use_b_group:
                for sub in mid.sub_groups:
                    _emit_sub_rows(group.name, mid.material, sub, "", 0, None, periods, lookup, rows)
                continue

            baseline = lookup.mid(key.split("::", 1)[0], mid.material, BASELINE_MONTH_KEY)
            target = setting.target if setting is not None else None
            mid_ppm = lambda k, g=group, m=mid: lookup.mid(g.name, m.material, k)  # noqa: E731
            rows.append(_target_row(
                rowId="M::" + key,
                display=mid.material,
                rowKind="group",
                baselinePpm=positive_or_null(baseline),
                targetPpm=target,
                achievementPercent=_achievement(target, _latest_ppm(periods, mid_ppm)),
                ppmByPeriod=_map(periods, mid_ppm),
            ))
    return rows


def _summary_row(row_id, parent_id, depth, level, group_name, model_name, process_type, display, periods, report, key):
    values = None
    if report is not None:
        for row in report.group_summary.get(key) or []:
            if row.is_total:
                values = row.ppm
                break
    return {
        "rowId": row_id,
        "parentRowId": parent_id,
        "depth": depth,
        "level": level,
        "groupName": group_name,
        "modelName": model_name,
        "processType": process_type,
        "display": display,
        "ppmByPeriod": period_map(periods, values),
    }


def _build_summary_rows(groups, periods, hier: HierReports) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for group in groups:
        group_id = "G::" + group.name
        rows.append(_summary_row(group_id, None, 0, "group", group.name, None, None, group.name, periods, hier.by_group, group.name))
        for mid in group.mid_groups:
            if mid.material.strip() == "" or not mid.line_shifts:
                continue
            key = model_key(group.name, mid.material)
            model_id = "M::" + key
            rows.append(_summary_row(model_id, group_id, 1, "model", group.name, mid.material, None, mid.material, periods, hier.by_mid, key))
            process_rows = hier.by_mid.group_summary.get(key) or [] if hier.by_mid is not None else []
            ordinal = 0
            for process in process_rows:
                if process.is_total:
                    continue
                rows.append({
                    "rowId": f"PT::{key}::{ordinal}",
                    "parentRowId": model_id,
                    "depth": 2,
                    "level": "process-type",
                    "groupName": group.name,
                    "modelName": mid.material,
                    "processType": process.process_type,
                    "display": process.process_type,
                    "ppmByPeriod": period_map(periods, process.ppm),
                })
                ordinal += 1
    return rows


def _sort_value(detail: LineShiftNgDetail, sort_key: str | None, report: LineShiftNgReport) -> float:
    if not sort_key:
        return 0.0
    start = next((i for i, c in enumerate(report.week_cols) if c.key == sort_key), -1)
    if start >= 0:
        for col in report.week_cols[start:]:
            value = detail.week_ppm.get(col.key, 0.0)
            if value > 0:
                return value
    return detail.date_ppm.get(sort_key, 0.0)


def _build_top_defects(groups, periods, report: LineShiftNgReport, sort_key: str | None) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    for group in groups:
        prefix = group.name + "::"
        scored = [
            (detail, _sort_value(detail, sort_key, report))
            for detail in report.details
            if detail.line_shift.startswith(prefix)
        ]
        ranked = sorted((item for item in scored if item[1] > 0), key=lambda item: -item[1])[:10]
        for rank, (detail, _ref) in enumerate(ranked, start=1):
            def by_kind(p, d=detail):
                table = {"date": d.date_ppm, "week": d.week_ppm, "month": d.month_ppm}.get(p["kind"])
                return table.get(p["key"], 0.0) if table is not None else 0.0

            result.append({
                "rank": rank,
                "lineShift": detail.line_shift,
                "processType": detail.process_type,
                "processName": detail.process_name,
                "ngName": detail.ng_name,
                "ppmByPeriod": {p["key"]: finite(by_kind(p)) for p in periods},
            })
    return result


def project(
    groups: list[ModelGroupRecord],
    hier: HierReports,
    mid_details: LineShiftNgReport,
    form_settings: dict[str, WeeklyReportFormSettingRecord],
) -> dict[str, Any]:
    """WeeklyTabDto JSON."""
    if hier.by_group is None:
        raise RuntimeError("Weekly group report is missing.")
    if hier.by_mid is None:
        raise RuntimeError("Weekly model report is missing.")
    by_group = hier.by_group
    periods = report_periods(by_group)
    weekly_periods = [p for p in periods if p["kind"] in ("week", "month")]
    lookup = HierPpmLookup(hier)

    targets = _build_target_rows(groups, weekly_periods, lookup, form_settings)
    summaries = _build_summary_rows(groups, periods, hier)
    trends = [
        {"id": row["rowId"], "label": row["display"], "groupName": row["groupName"], "ppmByPeriod": dict(row["ppmByPeriod"])}
        for row in summaries
        if row["level"] in ("group", "model")
    ]

    if len(by_group.week_cols) >= 2:
        sort_key: str | None = by_group.week_cols[1].key
    elif by_group.week_cols:
        sort_key = by_group.week_cols[0].key
    else:
        sort_key = by_group.date_cols[0].key if by_group.date_cols else None
    defects = _build_top_defects(groups, periods, mid_details, sort_key)

    return {
        "periods": periods,
        "targetRows": targets,
        "summaryRows": summaries,
        "trendSeries": trends,
        "topDefects": defects,
        "sortReferencePeriodKey": sort_key,
    }


def calculate(
    groups: list[ModelGroupRecord],
    start: date,
    end: date,
    hier: HierReports,
    ds: NgRateDataSet,
    form_settings: dict[str, WeeklyReportFormSettingRecord],
    progress: Log,
) -> dict[str, Any]:
    """BmesWeeklyReportCalculationService.CalculateAsync."""
    if not hier.has_data or hier.by_group is None:
        raise RuntimeError("Daily hierarchy is required for Weekly calculation.")
    mappings = build_group_mappings(groups)
    if not mappings.has_data:
        raise RuntimeError("No LineShift found in the selected groups.")

    progress(f"Reusing Daily hierarchy report: {ds.handle}")
    compute_line_shift_ng_details(ds, mappings.line_shift_list, progress, start, end)
    mid = compute_grouped_ng_details(ds, mappings.mid_mapping, progress, start, end)
    return project(groups, hier, mid, form_settings)
