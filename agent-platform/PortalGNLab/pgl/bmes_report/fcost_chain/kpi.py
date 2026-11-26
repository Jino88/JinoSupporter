"""KPI tab. Port of BmesKpiReportCalculationService.Calculate (KpiTabDto JSON).

The IPG source (IpgDefectService / MES050032) has no Tool, so `ipg` is always None here: the IPG lines are all
null and the "kpi-ipg-unavailable" warning is always added, as the .NET code does when the IPG fetch fails."""
from __future__ import annotations

from datetime import date
from typing import Any, Callable

from .dotnet import digits_of, finite
from .models import CorePartsKpiPeriod, CorePartsKpiSnapshot, FCostReport
from .projection import from_fcost

Json = dict[str, Any]


def _achievement(target: float, actual: float | None) -> float | None:
    return finite(target / actual * 100.0) if actual is not None and actual > 0 else None


def _period_key(kind: str, *candidates: str) -> str | None:
    prefix = "W:" if kind.lower() == "week" else "M:" if kind.lower() == "month" else ""
    if not prefix:
        return None
    for candidate in candidates:
        digits = digits_of(candidate or "")
        if len(digits) >= 6:
            return prefix + digits[:6]
    return None


def _build_core_map(snapshot: CorePartsKpiSnapshot | None) -> dict[str, CorePartsKpiPeriod]:
    result: dict[str, CorePartsKpiPeriod] = {}
    if snapshot is None:
        return result
    for period in snapshot.periods:
        key = _period_key(period.kind, period.pdate, period.code)
        if key is not None:
            result.setdefault(key, period)
    return result


def _line(
    kind: str, label: str, unit: str, periods: list[Json], value_of: Callable[[Json], float | None],
    annual_value: float | None = None,
) -> Json:
    values: dict[str, float | None] = {}
    for period in periods:
        if period["key"] in values:
            raise ValueError("An item with the same key has already been added. Key: " + period["key"])
        values[period["key"]] = finite(value_of(period))
    return {"kind": kind, "label": label, "unit": unit, "annualValue": finite(annual_value), "valuesByPeriod": values}


def _issue(code: str, message: str, source: str) -> Json:
    return {"code": code, "message": message, "source": source, "retryable": True}


def calculate(
    report: FCostReport,
    kpi_period_values: dict[int, dict[str, float]],
    core_parts: CorePartsKpiSnapshot | None,
    warnings: list[Json],
) -> Json:
    if core_parts is None:
        warnings.append(_issue("kpi-core-parts-unavailable", "Core-parts KPI source is unavailable.", "kpi-core-parts"))
    # IpgDefectKpiSnapshot is always null on the server.
    warnings.append(_issue("kpi-ipg-unavailable", "IPG KPI source is unavailable.", "kpi-ipg"))

    periods = [p for p in from_fcost(report) if p["kind"] in ("week", "month")]
    periods.sort(key=lambda p: (
        date.fromisoformat(p["startDate"]) if p["startDate"] else date.max,
        0 if p["kind"] == "month" else 1,
        p["key"].encode("utf-16-be", "surrogatepass"),
    ))
    core_by_key = _build_core_map(core_parts)

    def fcost(period: Json, field: str) -> float | None:
        index = period["sourceIndex"]
        value = kpi_period_values.get(index) if index is not None else None
        return value[field] if value is not None else None

    def core(period: Json, field: str) -> float | None:
        item = core_by_key.get(period["key"])
        return getattr(item, field) if item is not None else None

    return {
        "periods": periods,
        "metrics": [
            {
                "id": "main-excess-material-cost",
                "name": "초과투입 재료비(Main)",
                "type": "법인",
                "baselineValue": 1.79,
                "targetValue": 1.0,
                "unit": "percent",
                "lines": [
                    _line("actual", "실적", "percent", periods, lambda p: fcost(p, "totalRate")),
                    _line("achievement", "달성율", "percent", periods, lambda p: _achievement(1.0, fcost(p, "totalRate"))),
                    _line("excess-cost", "초과 투입 재료비", "usd", periods, lambda p: fcost(p, "totalCost")),
                    _line("sales-share", "매출대비비중", "none", periods, lambda _p: None),
                ],
            },
            {
                "id": "internalized-excess-material-cost",
                "name": "초과투입 재료비(내재화)",
                "type": "법인",
                "baselineValue": 0.95,
                "targetValue": 0.76,
                "unit": "percent",
                "lines": [
                    _line("actual", "실적", "percent", periods, lambda p: core(p, "total_rate_percent")),
                    _line("achievement", "달성율", "percent", periods,
                          lambda p: _achievement(0.76, core(p, "total_rate_percent"))),
                    _line("excess-cost", "초과 투입 재료비", "usd", periods, lambda p: core(p, "total_cost_usd")),
                    _line("sales-share", "매출대비비중", "none", periods, lambda _p: None),
                ],
            },
            {
                "id": "main-process-defect-improvement",
                "name": "Main 공정불량 개선율",
                "type": "법인",
                "baselineValue": 73934,
                "targetValue": 40000,
                "unit": "ppm",
                "lines": [
                    _line("actual", "실적", "ppm", periods, lambda p: fcost(p, "mainDefectAveragePpm")),
                    _line("achievement", "달성율", "percent", periods,
                          lambda p: _achievement(40000, fcost(p, "mainDefectAveragePpm"))),
                ],
            },
            {
                "id": "ipg-process-defect-improvement",
                "name": "IPG 공정불량 개선율",
                "type": "법인",
                "baselineValue": 1403,
                "targetValue": 1000,
                "unit": "ppm",
                "lines": [
                    _line("actual", "실적", "ppm", periods, lambda _p: None, None),
                    _line("achievement", "달성율", "percent", periods, lambda _p: None, None),
                ],
            },
        ],
    }
