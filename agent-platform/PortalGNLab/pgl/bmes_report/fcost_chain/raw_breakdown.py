"""FCOST raw-material breakdown (AI_TOOL_00001 view V). Port of LoadRawBreakdownAsync / BuildRawPeriods /
BuildRawLineShifts / ProjectRawBreakdown in BmesFCostReportCalculationService and of
BmesFcostActualService.FetchRawBreakdownAsync (view V rows only: BuildRawBreakdownRows + the merge).

Not ported: the optional read-only BMES DB lookup of unit prices and exchange rates (HasRawPriceConnection /
ApplyRawBreakdownPricesAsync) - there is no Tool for it, so priceByPeriod / equivalentQtyByPeriod stay empty and
exchangeRates is [], which is exactly what the .NET code gives without a DB connection. The per-period SQLite
cache is not ported either; every report asks the Tool again."""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal
from typing import Any, Callable

from pgl.models import ModelGroupRecord
from pgl.tool_client import ToolClient

from . import gateway
from .dotnet import (
    add_months,
    digits_of,
    fmt_n0,
    is_blank,
    iso_monday,
    iso_year_week,
    ordkey,
    today,
    upper,
    weeks_in_year,
)
from .models import KIND_MONTH, KIND_WEEK, FCostColumnMeta, FCostReport
from .projection import period_dto

Log = Callable[[str], None]

FACT = "GN"
PLANT = "3200"
RAW_BREAKDOWN_SOURCE = "PLATFORM_API AI_TOOL_00001 view V"


@dataclass
class RawPeriod:
    """BmesFcostRawBreakdownPeriod."""

    ordinal: int
    key: str  # "2026-19" for a week, "202605" for a month
    header: str
    kind: str  # "Week" / "Month"
    start_date: date
    end_date_exclusive: date


@dataclass
class RawLineShift:
    group_name: str
    model_name: str
    line_shift: str


@dataclass
class RawMaterialRow:
    group_name: str
    model_name: str
    material_code: str
    material_name: str
    fcost_by_period: dict[str, Decimal] = field(default_factory=dict)
    total_fcost_vnd: Decimal = Decimal(0)
    source_rows: int = 0


# --- period / line shift selection (BmesFCostReportCalculationService) -----------------------


def _sort_key(column: FCostColumnMeta) -> int:
    for candidate in (column.pdate, column.code):
        digits = digits_of(candidate or "")
        if digits and digits.isascii() and len(digits) <= 18:
            return int(digits)
    return column.index


def latest_period_indexes(report: FCostReport) -> list[int]:
    cols = report.columns
    weeks = sorted((i for i in range(len(cols)) if cols[i].kind == KIND_WEEK), key=lambda i: -_sort_key(cols[i]))[:4]
    months = sorted((i for i in range(len(cols)) if cols[i].kind == KIND_MONTH), key=lambda i: -_sort_key(cols[i]))[:3]
    return weeks + months


def build_raw_periods(report: FCostReport, indexes: list[int]) -> list[RawPeriod]:
    result: list[RawPeriod] = []
    for index in indexes:
        column = report.columns[index]
        digits = digits_of(column.pdate + column.code)
        if column.kind == KIND_WEEK and len(digits) >= 6 and digits.isascii():
            year, week = int(digits[:4]), int(digits[4:6])
            if 1 <= year <= 9999 and 1 <= week <= weeks_in_year(year):
                start = iso_monday(year, week)
                result.append(RawPeriod(len(result), f"{year:04d}-{week:02d}", column.header, "Week",
                                        start, start + timedelta(days=7)))
        elif column.kind == KIND_MONTH and len(digits) >= 6 and digits.isascii():
            year, month = int(digits[:4]), int(digits[4:6])
            if 1 <= year <= 9999 and 1 <= month <= 12:
                start = date(year, month, 1)
                result.append(RawPeriod(len(result), f"{year:04d}{month:02d}", column.header, "Month",
                                        start, add_months(start, 1)))
    return result


def build_raw_line_shifts(groups: list[ModelGroupRecord]) -> list[RawLineShift]:
    seen: set[str] = set()
    result: list[RawLineShift] = []
    for group in groups:
        for mid in group.mid_groups:
            for raw in mid.line_shifts:
                line_shift = raw.strip()
                if not line_shift or upper(line_shift) in seen:
                    continue
                seen.add(upper(line_shift))
                result.append(RawLineShift(
                    "-" if is_blank(group.name) else group.name.strip(),
                    group.name.strip() if is_blank(mid.material) else mid.material.strip(),
                    line_shift,
                ))
    return result


# --- view V (BmesFcostActualService) ---------------------------------------------------------


def _raw_window_start(period_code: str, sdate: date) -> date:
    if period_code == "M":
        return add_months(date(sdate.year, sdate.month, 1), -6)
    year, week = iso_year_week(sdate)
    return iso_monday(year, week) - timedelta(days=7 * 6)


def _fetch_raw_source_rows(client: ToolClient, periods: list[RawPeriod]) -> list[gateway.RawSourceRow]:
    keys = {p.key for p in periods}
    rows: list[gateway.RawSourceRow] = []
    groups: dict[str, list[RawPeriod]] = {}
    for period in periods:
        code = {"Week": "W", "Month": "M"}.get(period.kind)
        if code is not None:
            groups.setdefault(code, []).append(period)
    for code, group in groups.items():
        pending = sorted(group, key=lambda p: p.start_date, reverse=True)
        while pending:
            newest = pending[0]
            sdate = newest.end_date_exclusive - timedelta(days=1)
            if sdate > today():
                sdate = today()
            window_start = _raw_window_start(code, sdate)
            answer = gateway.fetch_raw_rows(client, sdate, code, FACT)
            rows.extend(r for r in answer if r.period_key in keys)
            pending = [p for p in pending if not (p is newest or window_start <= p.start_date <= sdate)]
    return rows


def build_raw_breakdown_rows(
    source: list[gateway.RawSourceRow], periods: list[RawPeriod], line_shifts: list[RawLineShift],
    fact: str, plant: str,
) -> dict[str, list[RawMaterialRow]]:
    period_keys = {p.key for p in periods}
    mapping: dict[str, RawLineShift] = {}
    for item in line_shifts:
        if not is_blank(item.line_shift):
            mapping.setdefault(upper(item.line_shift.strip()), item)

    sums: dict[tuple[str, str, str, str, str], tuple[Decimal, int, str, str]] = {}
    for r in source:
        if r.period_key not in period_keys or upper(r.facility) != upper(fact) or upper(r.plant) != upper(plant):
            continue
        line_shift = r.product_name + "_" + r.line
        if upper(line_shift) not in mapping:
            continue
        key = (r.period_key, upper(line_shift), upper(r.line), upper(r.product_code), upper(r.material_code))
        net, rows, code, name = sums.get(key, (Decimal(0), 0, "", ""))
        sums[key] = (
            net + r.actual_vnd - r.standard_vnd,
            rows + 1,
            code if code else r.material_code,
            name if name else r.material_name,
        )

    rows_by_period: dict[str, dict[str, RawMaterialRow]] = {}
    for (period, line_shift, _line, _product, _material), (net, rows, code, name) in sums.items():
        fcost = net.quantize(Decimal(1), rounding=ROUND_HALF_UP)
        if fcost <= 0:
            continue
        line_map = mapping[line_shift]
        by_key = rows_by_period.setdefault(period, {})
        row_key = upper("\t".join([line_map.group_name, line_map.model_name, code, name]))
        row = by_key.get(row_key)
        if row is None:
            row = RawMaterialRow(line_map.group_name, line_map.model_name, code, name)
            by_key[row_key] = row
        row.fcost_by_period[period] = row.fcost_by_period.get(period, Decimal(0)) + fcost
        row.total_fcost_vnd += fcost
        row.source_rows += rows
    return {period: _sort_rows(by_key.values()) for period, by_key in rows_by_period.items()}


def _sort_rows(rows) -> list[RawMaterialRow]:
    kept = [r for r in rows if r.total_fcost_vnd > 0]
    return sorted(kept, key=lambda r: (ordkey(r.group_name), ordkey(r.model_name), -r.total_fcost_vnd,
                                       ordkey(r.material_name)))


def _merge(periods: list[RawPeriod], per_period: dict[str, list[RawMaterialRow]]) -> list[RawMaterialRow]:
    rows: dict[str, RawMaterialRow] = {}
    for period in periods:
        for source in per_period.get(period.key, []):
            row_key = upper("\t".join([source.group_name, source.model_name, source.material_code, source.material_name]))
            row = rows.get(row_key)
            if row is None:
                row = RawMaterialRow(source.group_name, source.model_name, source.material_code, source.material_name)
                rows[row_key] = row
            for key, value in source.fcost_by_period.items():
                row.fcost_by_period[key] = row.fcost_by_period.get(key, Decimal(0)) + value
            row.total_fcost_vnd += source.total_fcost_vnd
            row.source_rows += source.source_rows
    return _sort_rows(rows.values())


def fetch_raw_breakdown(client: ToolClient, periods: list[RawPeriod], line_shifts: list[RawLineShift]):
    """BmesFcostActualService.FetchRawBreakdownAsync without prices; returns (periods, rows)."""
    periods = sorted((p for p in periods if p.key.strip() and p.start_date < p.end_date_exclusive),
                     key=lambda p: p.ordinal)
    distinct: dict[str, RawLineShift] = {}
    for item in line_shifts:
        if is_blank(item.line_shift):
            continue
        distinct.setdefault(upper(item.line_shift.strip()), replace(item, line_shift=item.line_shift.strip()))
    shifts = list(distinct.values())
    if not periods or not shifts:
        return periods, []

    source = _fetch_raw_source_rows(client, periods)
    rows_by_period = build_raw_breakdown_rows(source, periods, shifts, FACT.strip(), PLANT.strip())
    return periods, _merge(periods, rows_by_period)


# --- report-level step (LoadRawBreakdownAsync) -----------------------------------------------


def _normalize_raw_period_key(key: str) -> str:
    digits = digits_of(key or "")
    return ("W:" if "-" in (key or "") else "M:") + digits


def _decimal_json(value: Decimal) -> int | float:
    return int(value) if value == value.to_integral_value() else float(value)


def project_raw_breakdown(periods: list[RawPeriod], rows: list[RawMaterialRow]) -> dict[str, Any]:
    period_dtos = []
    for index, period in enumerate(periods):
        digits_key = period.key.replace("-", "")
        is_week = period.kind.lower() == "week"
        dto = period_dto(("W:" if is_week else "M:") + digits_key, "week" if is_week else "month",
                         period.header, index)
        dto["startDate"] = period.start_date.isoformat()
        dto["endDateExclusive"] = period.end_date_exclusive.isoformat()
        period_dtos.append(dto)
    return {
        "sourceTable": RAW_BREAKDOWN_SOURCE,
        "nameSource": RAW_BREAKDOWN_SOURCE,
        "warningMessage": None,
        "periods": period_dtos,
        "exchangeRates": [],
        "rows": [
            {
                "groupName": row.group_name,
                "modelName": row.model_name,
                "materialCode": row.material_code,
                "materialName": row.material_name,
                "fcostVndByPeriod": {_normalize_raw_period_key(k): _decimal_json(v) for k, v in row.fcost_by_period.items()},
                "equivalentQtyByPeriod": {},
                "priceByPeriod": {},
                "totalFcostVnd": _decimal_json(row.total_fcost_vnd),
                "sourceRows": row.source_rows,
            }
            for row in rows
        ],
    }


def load_raw_breakdown(
    client: ToolClient, report: FCostReport, groups: list[ModelGroupRecord], log: Log, warnings: list[dict[str, Any]]
) -> dict[str, Any] | None:
    periods = build_raw_periods(report, latest_period_indexes(report))
    line_shifts = build_raw_line_shifts(groups)
    if not periods or not line_shifts:
        return None

    try:
        log(f"Loading FCOST raw material breakdown from BMES API ({fmt_n0(len(periods))} period(s), "
            f"{fmt_n0(len(line_shifts))} line shift(s))...")
        result_periods, rows = fetch_raw_breakdown(client, periods, line_shifts)
        log(f"FCOST raw material breakdown ready: {fmt_n0(len(rows))} row(s).")
        return project_raw_breakdown(result_periods, rows)
    except Exception:
        warnings.append({
            "code": "fcost-raw-breakdown-unavailable",
            "message": "FCOST raw material breakdown is unavailable.",
            "source": "fcost",
            "retryable": True,
        })
        log("[WARN] FCOST raw material breakdown unavailable.")
        return None
