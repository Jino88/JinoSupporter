"""Port of BmesFCostReportCalculationService.ProjectDataset and its helpers (FCostDatasetDto JSON)."""
from __future__ import annotations

import json
from dataclasses import dataclass
from typing import Any, Mapping

from pgl.bmes_report.contracts import NgRateTrend, model_key
from pgl.models import ModelGroupRecord

from .dotnet import digits_of, finite, is_blank, ordkey, parse_double
from .models import (
    KIND_DAY,
    KIND_MONTH,
    KIND_WEEK,
    FCostColumnMeta,
    FCostMaterialBlock,
    FCostReport,
    FCostSubGroupAggregate,
)
from .projection import from_fcost

DEFAULT_BASELINE_RATE = 6.12
TREND_REMAINDER_MIN_SHARE_PERCENT = 0.05
DEFAULT_TARGET_RATES = (2.0, 0.7)
DEFAULT_ACTION_ITEMS = "목표불량률 모델 정렬 161016, X526/626 기본값 T/F 체크"

REMAINDER_MODEL_NAME = "기타_누락"

Json = dict[str, Any]


@dataclass
class _Hierarchy:
    row_id: str
    parent_row_id: str | None
    display: str
    group_name: str
    model_name: str
    ng_group_key: str
    depth: int
    matched_material_count: int
    input_by_col: list[float]
    cost_by_col: list[float]
    source_rate_by_col: list[float]


def _value_at(values: list[float] | None, index: int) -> float:
    return values[index] if values is not None and 0 <= index < len(values) else 0.0


def _resolve_rate(source_rate: float, inp: float, cost: float) -> float:
    return source_rate if source_rate > 0 else cost / inp * 100.0 if inp > 0 else 0.0


def _map_by_index(periods: list[Json], value_of) -> dict[str, float | None]:
    result: dict[str, float | None] = {}
    for period in periods:
        key = period["key"]
        if key in result:
            raise ValueError("An item with the same key has already been added. Key: " + key)
        index = period["sourceIndex"] if period["sourceIndex"] is not None else period["sortOrder"]
        result[key] = finite(value_of(index))
    return result


def _null_if_empty(value: str) -> str | None:
    return None if is_blank(value) else value


# --- trend lookup ---------------------------------------------------------------------------


def _trend_group_candidates(key: str):
    current = key.strip()
    while len(current) > 0:
        yield current
        separator = current.rfind("::")
        if separator <= 0:
            return
        current = current[:separator]


def _trend_period_candidates(column: FCostColumnMeta):
    digits = digits_of(column.pdate + column.code)
    kind = column.kind
    if kind == KIND_WEEK and len(digits) >= 6:
        yield "W:" + digits[:6]
    if kind == KIND_MONTH and len(digits) >= 6:
        yield "M:" + digits[:6]
    if kind == KIND_DAY and len(digits) >= 8:
        yield f"{digits[:4]}-{digits[4:6]}-{digits[6:8]}"
    if not is_blank(column.code):
        yield column.code
    if not is_blank(column.pdate):
        yield column.pdate


def lookup_trend_ppm(trend: NgRateTrend, report: FCostReport, group_key: str, column_index: int) -> float:
    if column_index < 0 or column_index >= len(report.columns):
        return 0.0
    column = report.columns[column_index]
    for period_key in _trend_period_candidates(column):
        for key in _trend_group_candidates(group_key):
            total = next((row for row in trend.group_summary.get(key, []) if row.is_total), None)
            if total is not None and period_key in total.ppm:
                return total.ppm[period_key]
    return 0.0


# --- totals / hierarchy ---------------------------------------------------------------------


def _compute_totals(report: FCostReport, count: int) -> tuple[list[float], list[float]]:
    inp = [0.0] * count
    cost = [0.0] * count
    if report.total is not None:
        for i in range(count):
            inp[i] = report.total.input.get_col(i + 1) if report.total.input is not None else 0.0
            cost[i] = report.total.cost.get_col(i + 1) if report.total.cost is not None else 0.0
        if any(v > 0 for v in inp) and any(v > 0 for v in cost):
            return inp, cost
        inp = [0.0] * count
        cost = [0.0] * count

    for material in report.materials:
        for i in range(count):
            inp[i] += material.input.get_col(i + 1) if material.input is not None else 0.0
            cost[i] += material.cost.get_col(i + 1) if material.cost is not None else 0.0
    if any(v > 0 for v in inp) and any(v > 0 for v in cost):
        return inp, cost
    inp = [0.0] * count
    cost = [0.0] * count

    for sub in report.sub_groups:
        for i in range(count):
            inp[i] += _value_at(sub.input_by_col, i)
            cost[i] += _value_at(sub.cost_by_col, i)
    return inp, cost


def _compute_total_rates(report: FCostReport, count: int, inp: list[float], cost: list[float]) -> list[float]:
    result = [0.0] * count
    for i in range(count):
        numerator = 0.0
        source_input = 0.0
        for sub in report.sub_groups:
            weight = _value_at(sub.input_by_col, i)
            if weight <= 0:
                continue
            numerator += _value_at(sub.source_rate_by_col, i) * weight
            source_input += weight
        result[i] = (
            numerator / source_input if source_input > 0 else cost[i] / inp[i] * 100.0 if inp[i] > 0 else 0.0
        )
    return result


def _parse_sub_path(key: str) -> list[str]:
    first = key.find("::")
    second = -1 if first < 0 else key.find("::", first + 2)
    if second < 0 or second + 2 >= len(key):
        return []
    return key[second + 2:].split(" / ")


def _aggregate(
    source: list[FCostSubGroupAggregate], count: int, row_id: str, parent_id: str | None, display: str,
    group_name: str, model_name: str, ng_key: str, depth: int,
) -> _Hierarchy:
    inp = [0.0] * count
    cost = [0.0] * count
    rate_numerator = [0.0] * count
    rate_input = [0.0] * count
    materials = 0
    for row in source:
        materials += row.matched_material_count
        for i in range(count):
            weight = _value_at(row.input_by_col, i)
            inp[i] += weight
            cost[i] += _value_at(row.cost_by_col, i)
            rate_numerator[i] += _value_at(row.source_rate_by_col, i) * weight
            rate_input[i] += weight
    rates = [rate_numerator[i] / rate_input[i] if rate_input[i] > 0 else 0.0 for i in range(count)]
    return _Hierarchy(row_id, parent_id, display, group_name, model_name, ng_key, depth, materials, inp, cost, rates)


def _build_hierarchy(report: FCostReport) -> list[_Hierarchy]:
    rows: list[_Hierarchy] = []
    count = len(report.columns)

    by_mid: dict[tuple[str, str], list[FCostSubGroupAggregate]] = {}
    for row in report.sub_groups:
        by_mid.setdefault((row.group_name, row.mid_group_name), []).append(row)

    for (group_name, mid_name), mid_rows in sorted(
        by_mid.items(), key=lambda kv: (ordkey(kv[0][0]), ordkey(kv[0][1]))
    ):
        mid_id = f"M::{group_name}::{mid_name}"
        rows.append(_aggregate(mid_rows, count, mid_id, None, mid_name, group_name, mid_name,
                               f"{group_name}::{mid_name}", 0))

        items = [(row, _parse_sub_path(row.sub_group_key)) for row in mid_rows]
        by_sub: dict[str, list[tuple[FCostSubGroupAggregate, list[str]]]] = {}
        for row, segments in items:
            by_sub.setdefault(segments[0] if segments else row.display, []).append((row, segments))

        for sub_key, sub_items in by_sub.items():
            sub_id = f"S1::{mid_id}::{sub_key}"
            rows.append(_aggregate([row for row, _ in sub_items], count, sub_id, mid_id, sub_key, group_name,
                                   mid_name, f"{group_name}::{mid_name}::{sub_key}", 1))
            for row, segments in sub_items:
                if len(segments) > 1:
                    rows.append(_Hierarchy(
                        "S2::" + row.sub_group_key, sub_id, segments[-1], group_name, mid_name,
                        row.sub_group_key.replace(" / ", "::"), 2, row.matched_material_count,
                        row.input_by_col, row.cost_by_col, row.source_rate_by_col))
    return rows


# --- DTO projections ------------------------------------------------------------------------


def _project_material(material: FCostMaterialBlock, periods: list[Json]) -> Json:
    def col(block, i):
        return block.get_col(i + 1) if block is not None else 0.0

    return {
        "displayName": material.display_name,
        "productGroup": _null_if_empty(material.product_group),
        "modelNo": _null_if_empty(material.model_no),
        "material": _null_if_empty(material.material),
        "verid": _null_if_empty(material.verid),
        "inputQtyByPeriod": _map_by_index(periods, lambda i: col(material.input, i)),
        "fcostUsdByPeriod": _map_by_index(periods, lambda i: col(material.cost, i)),
        "sourceRatePercentByPeriod": _map_by_index(
            periods, lambda i: _resolve_rate(col(material.rate, i), col(material.input, i), col(material.cost, i))),
    }


def _has_trend_data(inp: list[float], cost: list[float]) -> bool:
    return any(v > 0 for v in inp) or any(v > 0 for v in cost)


def _build_trend_rows(
    report: FCostReport, trend: NgRateTrend | None, groups: list[ModelGroupRecord], periods: list[Json],
    hierarchy: list[_Hierarchy], total_input: list[float], total_cost: list[float],
) -> list[Json]:
    result: list[Json] = []
    emitted: set[str] = set()
    for group in sorted(groups, key=lambda g: (g.sort_order, ordkey(g.name))):
        if is_blank(group.name) or group.name in emitted:
            continue
        emitted.add(group.name)
        group_rows = [row for row in report.sub_groups if row.group_name == group.name]
        if not group_rows:
            continue
        count = len(periods)
        inp = [0.0] * count
        cost = [0.0] * count
        for source in group_rows:
            for i in range(count):
                inp[i] += _value_at(source.input_by_col, i)
                cost[i] += _value_at(source.cost_by_col, i)
        if not any(v > 0 for v in inp) and not any(v > 0 for v in cost):
            continue

        result.append({
            "rowId": "G::" + group.name,
            "parentRowId": None,
            "depth": 0,
            "groupName": group.name,
            "modelName": group.name,
            "ngGroupKey": group.name,
            "inputQtyByPeriod": _map_by_index(periods, lambda i: inp[i]),
            "fcostUsdByPeriod": _map_by_index(periods, lambda i: cost[i]),
            "ngPpmByPeriod": _map_by_index(
                periods, lambda i: 0.0 if trend is None else lookup_trend_ppm(trend, report, group.name, i)),
            "fcostSharePercentByPeriod": _map_by_index(
                periods, lambda i: cost[i] / total_cost[i] * 100.0 if total_cost[i] > 0 else 0.0),
        })

    if not result:
        candidates = [row for row in hierarchy if row.depth == 0 and _has_trend_data(row.input_by_col, row.cost_by_col)]
        for row in sorted(candidates, key=lambda r: ordkey(r.display)):
            result.append({
                "rowId": row.row_id,
                "parentRowId": None,
                "depth": 0,
                "groupName": "",
                "modelName": row.display,
                "ngGroupKey": row.ng_group_key,
                "inputQtyByPeriod": _map_by_index(periods, lambda i, r=row: _value_at(r.input_by_col, i)),
                "fcostUsdByPeriod": _map_by_index(periods, lambda i, r=row: _value_at(r.cost_by_col, i)),
                "ngPpmByPeriod": _map_by_index(
                    periods, lambda i, r=row: 0.0 if trend is None else lookup_trend_ppm(trend, report, r.ng_group_key, i)),
                "fcostSharePercentByPeriod": _map_by_index(
                    periods,
                    lambda i, r=row: _value_at(r.cost_by_col, i) / total_cost[i] * 100.0 if total_cost[i] > 0 else 0.0),
            })

    _append_remainder_trend_row(result, periods, total_input, total_cost)
    return result


def _append_remainder_trend_row(
    rows: list[Json], periods: list[Json], total_input: list[float], total_cost: list[float]
) -> None:
    if not rows or not periods:
        return
    remainder_input = [0.0] * len(periods)
    remainder_cost = [0.0] * len(periods)
    meaningful = False
    for i, period in enumerate(periods):
        key = period["key"]
        shown_input = 0.0
        shown_cost = 0.0
        for row in rows:
            shown_input += row["inputQtyByPeriod"].get(key) or 0.0
            shown_cost += row["fcostUsdByPeriod"].get(key) or 0.0
        input_difference = total_input[i] - shown_input
        cost_difference = total_cost[i] - shown_cost
        if input_difference < 0 and abs(input_difference) < 0.5:
            input_difference = 0.0
        if cost_difference < 0 and abs(cost_difference) < 0.5:
            cost_difference = 0.0
        remainder_input[i] = max(0.0, input_difference)
        remainder_cost[i] = max(0.0, cost_difference)
        if total_cost[i] > 0 and remainder_cost[i] / total_cost[i] * 100.0 >= TREND_REMAINDER_MIN_SHARE_PERCENT:
            meaningful = True
    if not meaningful:
        return

    rows.append({
        "rowId": "M::__BMES_REMAINDER__",
        "parentRowId": None,
        "depth": 0,
        "groupName": "",
        "modelName": REMAINDER_MODEL_NAME,
        "ngGroupKey": "",
        "inputQtyByPeriod": _map_by_index(periods, lambda i: remainder_input[i]),
        "fcostUsdByPeriod": _map_by_index(periods, lambda i: remainder_cost[i]),
        "ngPpmByPeriod": _map_by_index(periods, lambda i: 0.0),
        "fcostSharePercentByPeriod": _map_by_index(
            periods, lambda i: remainder_cost[i] / total_cost[i] * 100.0 if total_cost[i] > 0 else 0.0),
    })


# --- settings -------------------------------------------------------------------------------


def _setting(settings: Mapping[str, Any], key: str) -> str | None:
    """WebRepository.GetSetting: a missing or empty value is null."""
    value = settings.get(key)
    if value is None:
        return None
    if isinstance(value, (dict, list)):
        return json.dumps(value)
    text = str(value)
    return text if len(text) > 0 else None


def _read_double_setting(settings: Mapping[str, Any], key: str, fallback: float) -> float:
    value = settings.get(key)
    if isinstance(value, bool) or value is None:
        return fallback
    parsed = parse_double(value)
    return parsed if parsed is not None else fallback


def _reject_constant(constant: str):
    raise ValueError(constant)  # System.Text.Json refuses NaN / Infinity literals


def _read_target_rates(settings: Mapping[str, Any]) -> dict[str, float]:
    text = _setting(settings, "FCostWeeklyReport:ModelTargetRates")
    if is_blank(text):
        return {}
    try:
        parsed = json.loads(text, parse_constant=_reject_constant)
        if parsed is None:
            return {}
        if not isinstance(parsed, dict):
            return {}
        result: dict[str, float] = {}
        for key, value in parsed.items():
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                return {}
            if is_blank(key):
                continue
            if key.strip() in result:
                return {}  # ToDictionary throws on the duplicate; the .NET code answers an empty map
            result[key.strip()] = float(value)
        return result
    except ValueError:
        return {}


def _build_target_defect_rate(
    report: FCostReport, trend: NgRateTrend | None, groups: list[ModelGroupRecord], periods: list[Json],
    hierarchy: list[_Hierarchy], total_rates: list[float], settings: Mapping[str, Any],
) -> Json:
    target_rates = _read_target_rates(settings)
    action_text = _setting(settings, "FCostWeeklyReport:ActionItems")
    if action_text is None:
        action_text = DEFAULT_ACTION_ITEMS
    actions = [line.strip() for line in action_text.replace("\r\n", "\n").split("\n") if line.strip()]
    rows: list[Json] = []

    def latest_week(actual: dict[str, float | None]) -> float:
        for period in periods:
            if period["kind"] == "week":
                value = actual.get(period["key"]) or 0.0
                if value > 0:
                    return value
        return 0.0

    def row_dto(name: str, actual: dict[str, float | None]) -> Json:
        latest = latest_week(actual)
        target_ppm = target_rates.get(name)
        return {
            "modelName": name,
            "targetPpm": target_ppm,
            "achievementPercent": (
                finite(target_ppm / latest * 100.0) if target_ppm is not None and target_ppm > 0 and latest > 0 else None
            ),
            "actualPpmByPeriod": actual,
        }

    if trend is not None:
        for group in sorted(groups, key=lambda g: (g.sort_order, ordkey(g.name))):
            for mid in group.mid_groups:
                if is_blank(mid.material):
                    continue
                trend_key = model_key(group.name, mid.material)
                actual = _actual_by_period(
                    periods, lambda p: finite(lookup_trend_ppm(
                        trend, report, trend_key, p["sourceIndex"] if p["sourceIndex"] is not None else -1)))
                rows.append(row_dto(mid.material, actual))
    else:
        for row in (r for r in hierarchy if r.depth == 0):
            def ppm(p, row=row):
                index = p["sourceIndex"] if p["sourceIndex"] is not None else -1
                return finite(_resolve_rate(
                    _value_at(row.source_rate_by_col, index), _value_at(row.input_by_col, index),
                    _value_at(row.cost_by_col, index)) * 10_000.0)
            rows.append(row_dto(row.display, _actual_by_period(periods, ppm)))

    total_actual: dict[str, float | None] = {}
    for period in periods:
        index = period["sourceIndex"]
        total_actual[period["key"]] = (
            finite(total_rates[index] * 10_000.0) if index is not None and 0 <= index < len(total_rates) else None
        )

    return {
        "defaultBaselineRatePercent": _read_double_setting(settings, "FCostWeeklyReport:BaselineRate", DEFAULT_BASELINE_RATE),
        "defaultTargetRatePercent": [
            _read_double_setting(settings, "FCostWeeklyReport:FirstTargetRate", DEFAULT_TARGET_RATES[0]),
            _read_double_setting(settings, "FCostWeeklyReport:SecondTargetRate", DEFAULT_TARGET_RATES[1]),
        ],
        "actionItems": actions,
        "rows": rows,
        "totalActualPpmByPeriod": total_actual,
    }


def _actual_by_period(periods: list[Json], value_of) -> dict[str, float | None]:
    result: dict[str, float | None] = {}
    for period in periods:
        if period["key"] in result:
            raise ValueError("An item with the same key has already been added. Key: " + period["key"])
        result[period["key"]] = value_of(period)
    return result


# --- entry ----------------------------------------------------------------------------------


def project_dataset(
    report: FCostReport, trend: NgRateTrend | None, groups: list[ModelGroupRecord], raw_breakdown: Json | None,
    settings: Mapping[str, Any],
) -> Json:
    periods = from_fcost(report)
    count = len(periods)
    total_input, total_cost = _compute_totals(report, count)
    total_rates = _compute_total_rates(report, count, total_input, total_cost)
    hierarchy = _build_hierarchy(report)
    trend_rows = _build_trend_rows(report, trend, groups, periods, hierarchy, total_input, total_cost)

    return {
        "periods": periods,
        "totals": {
            "inputQtyByPeriod": _map_by_index(periods, lambda i: total_input[i]),
            "fcostUsdByPeriod": _map_by_index(periods, lambda i: total_cost[i]),
            "ratePercentByPeriod": _map_by_index(periods, lambda i: total_rates[i]),
        },
        "trendRows": trend_rows,
        "hierarchyRows": [
            {
                "rowId": row.row_id,
                "parentRowId": row.parent_row_id,
                "depth": row.depth,
                "groupName": row.group_name,
                "modelName": row.model_name,
                "ngGroupKey": row.ng_group_key,
                "display": row.display,
                "matchedMaterialCount": row.matched_material_count,
                "inputQtyByPeriod": _map_by_index(periods, lambda i, r=row: _value_at(r.input_by_col, i)),
                "fcostUsdByPeriod": _map_by_index(periods, lambda i, r=row: _value_at(r.cost_by_col, i)),
                "sourceRatePercentByPeriod": _map_by_index(
                    periods,
                    lambda i, r=row: _resolve_rate(
                        _value_at(r.source_rate_by_col, i), _value_at(r.input_by_col, i), _value_at(r.cost_by_col, i))),
            }
            for row in hierarchy
        ],
        "materials": [_project_material(m, periods) for m in report.materials],
        "unmappedMaterials": [_project_material(m, periods) for m in report.unmapped_materials],
        "rawBreakdown": raw_breakdown,
        "targetDefectRate": _build_target_defect_rate(
            report, trend, groups, periods, hierarchy, total_rates, settings),
    }


def kpi_period_values(report: FCostReport, dataset: Json) -> dict[int, dict[str, float]]:
    """BuildKpiPeriodValues: per week/month column the total F-COST, total rate and the average model PPM."""
    result: dict[int, dict[str, float]] = {}
    for index, column in enumerate(report.columns):
        if column.kind not in (KIND_WEEK, KIND_MONTH):
            continue
        period_key = dataset["periods"][index]["key"]
        model_ppm = [
            ppm
            for ppm in (
                (row["ngPpmByPeriod"].get(period_key) or 0.0)
                for row in dataset["trendRows"]
                if row["parentRowId"] is None and row["depth"] == 0 and row["modelName"] != REMAINDER_MODEL_NAME
            )
            if ppm > 0
        ]
        total_cost = report.total.cost.get_col(index + 1) if report.total is not None and report.total.cost is not None else 0.0
        total_rate = report.total.rate.get_col(index + 1) if report.total is not None and report.total.rate is not None else 0.0
        total = 0.0
        for ppm in model_ppm:
            total += ppm
        result[index] = {
            "totalCost": total_cost,
            "totalRate": total_rate,
            "mainDefectAveragePpm": total / len(model_ppm) if model_ppm else 0.0,
        }
    return result
