"""NG record fetch (AI_TOOL_00055 view S) → de-duplicated in-memory data set.

Port of BmesGateway.MES020210.cs (parameters, column map, 3-month windows) and the fetch part of
NgRateService.FetchAndSaveAsync (de-duplication, LineShift pre-filter, Routing/Reason tables).
The SQLite NgRateCache is not ported: every day is fetched, nothing is stored.
"""
from __future__ import annotations

import calendar
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any, Callable

from ...tool_client import MAX_PERIOD_MONTHS, ToolClient, ToolResult, ToolResultSet
from .common import format_double, n0, normalize_text, parse_qty

NG_RECORD_TOOL = "AI_TOOL_00055"

# Tool column name → internal column name (BmesGateway.NgRecordColumnMap). Keys are looked up
# case-insensitively; the removed VERID column is dropped.
NG_RECORD_COLUMN_MAP = {
    "AUFNR": "WORKORDER",
    "WERKS": "PLANT",
    "VERID_TX": "PRODUCTION_LINE",
    "ZSHIF": "Shift",
    "WDATE": "PRODUCT_DATE",
    "MATNR": "MATERIALCODE",
    "MAKTX": "MATERIALNAME",
    "KTSCH": "PROCESSCODE",
    "KTSCH_TX": "PROCESSNAME",
    "ZCODE": "NGCODE",
    "ZCODE_TX": "NGNAME",
    "INQTY_O": "QTYINPUT",
    "USEYN": "USE",
    "NGQTY_O": "QTYNG",
    "INQTY": "INPUTQUANTITY",
    "NGQTY": "NGQUANTITY",
    "PLNFL": "WORKODER",
    "VORNR": "ACTIVITYNO",
    "ERNAM": "LASTREGPERSON",
    "ERDAT": "LASTREGDATE",
}
_COLUMN_MAP_LOWER = {k.lower(): v for k, v in NG_RECORD_COLUMN_MAP.items()}
_SKIP_COLUMNS = {"verid"}

DEFAULT_PLANTS = ("3200", "3220")


@dataclass
class OrgRow:
    """NgRateReportService.OrgRow (quantities parsed, names normalized)."""

    material_name: str = ""
    line_shift: str = ""
    process_code: str = ""
    process_name: str = ""
    ng_name: str = ""
    process_type: str = ""
    product_date: str = ""
    qty_input: float = 0.0
    qty_ng: float = 0.0


@dataclass
class RawRow:
    """NgRateDataRow: raw text values as the Tool / cache carried them."""

    material_name: str
    production_line: str
    line_shift: str
    process_code: str
    process_name: str
    ng_name: str
    qty_input: str
    qty_ng: str
    product_date: str


@dataclass
class RoutingEntry:
    model_name: str
    process_code: str
    process_name: str  # normalized
    process_type: str  # normalized


@dataclass
class ReasonEntry:
    process_name: str  # normalized
    ng_name: str  # normalized
    reason: str


@dataclass
class NgRateDataSet:
    handle: str
    rows: list[RawRow]
    routing: list[RoutingEntry]
    reasons: list[ReasonEntry]


_sequence = 0


def ng_record_parameters(werks: str, start: date, end: date) -> dict[str, Any]:
    """BmesGateway.NgRecordParameters (INPYN is left out on purpose)."""
    return {"ZTYPE": "S", "WERKS": werks, "FRDAT": start.isoformat(), "STDAT": end.isoformat()}


def _add_months(day: date, months: int) -> date:
    """DateTime.AddMonths: the day is clamped to the target month's length."""
    index = day.year * 12 + (day.month - 1) + months
    year, month = divmod(index, 12)
    month += 1
    return date(year, month, min(day.day, calendar.monthrange(year, month)[1]))


def split_period(start: date, end: date, max_months: int = MAX_PERIOD_MONTHS) -> list[tuple[date, date]]:
    """BmesToolRows.SplitPeriod: consecutive windows of at most max_months calendar months."""
    windows: list[tuple[date, date]] = []
    s = start
    while s <= end:
        e = _add_months(s, max_months) - timedelta(days=1)
        if e > end:
            e = end
        windows.append((s, e))
        s = e + timedelta(days=1)
    return windows


def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "True" if value else "False"  # JsonElement.ToString() of a JSON boolean
    return str(value)


def _find_set(result: ToolResult, *columns: str) -> ToolResultSet | None:
    """BmesToolRows.FindSet: the largest result set that has all the columns (first on a tie)."""
    candidates = [s for s in result.result_sets if all(s.column(c) >= 0 for c in columns)]
    if not candidates:
        return None
    return max(candidates, key=lambda s: len(s.rows))  # max() keeps the first of equals


def ng_record_rows(result: ToolResult) -> list[dict[str, str]]:
    """BmesGateway.NgRecordRowsFromResult: one dict per row, keys = internal column names lower-cased."""
    found = _find_set(result, "AUFNR", "WDATE", "NGQTY_O")
    if found is None:
        return []
    rows = []
    for source in found.rows:
        row: dict[str, str] = {}
        for i, name in enumerate(found.columns):
            if i >= len(source):
                break
            lowered = name.lower()
            if lowered in _SKIP_COLUMNS:
                continue
            row[_COLUMN_MAP_LOWER.get(lowered, name).lower()] = _cell_text(source[i])
        rows.append(row)
    return rows


def fetch_plant_rows(
    client: ToolClient, werks: str, start: date, end: date, log: Callable[[str], None]
) -> list[dict[str, str]] | None:
    """BmesGateway.FetchNgRecordsAsync: None when any call failed (a warning was logged)."""
    try:
        rows: list[dict[str, str]] = []
        for window_start, window_end in split_period(start, end):
            result = client.execute(NG_RECORD_TOOL, ng_record_parameters(werks, window_start, window_end))
            rows.extend(ng_record_rows(result))
        log(f"  WERKS {werks}: {n0(len(rows))} rows")
        return rows
    except Exception as ex:  # the C# code catches everything and reports a warning
        log(f"[WARN] WERKS {werks} API error: {ex}")
        return None


def _col(row: dict[str, str], key: str) -> str:
    return row.get(key.lower(), "").strip()


def _resolve_row(a: dict[str, str], b: dict[str, str]) -> dict[str, str]:
    """NgRateService.ResolveRow (auto-resolution of duplicate rows)."""
    input_a, input_b = parse_qty(_col(a, "QTYINPUT")), parse_qty(_col(b, "QTYINPUT"))
    ng_a, ng_b = parse_qty(_col(a, "QTYNG")), parse_qty(_col(b, "QTYNG"))
    if input_a == input_b and ng_a == ng_b:
        return b
    if input_a != input_b:
        return a if input_a > input_b else b
    a_zero, b_zero = ng_a == 0, ng_b == 0
    if a_zero != b_zero:
        return b if a_zero else a
    if a_zero:
        return b
    merged = dict(b)
    merged["qtyng"] = format_double(ng_a + ng_b)
    return merged


def remove_duplicates(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    """NgRateService.RemoveDuplicates: one row per (line, code, process, NG, material, date, shift)."""
    groups: dict[str, list[dict[str, str]]] = {}
    for row in rows:
        key = (
            f"{_col(row, 'PRODUCTION_LINE')}|{_col(row, 'PROCESSCODE')}|{normalize_text(_col(row, 'PROCESSNAME'))}|"
            f"{normalize_text(_col(row, 'NGNAME'))}|{_col(row, 'MATERIALNAME')}|{_col(row, 'PRODUCT_DATE')}|"
            f"{_col(row, 'Shift')}"
        )
        groups.setdefault(key, []).append(row)
    result = []
    for group in groups.values():
        if len(group) == 1:
            result.append(group[0])
            continue
        selected = group[-1]
        for i in range(len(group) - 2, -1, -1):
            selected = _resolve_row(group[i], selected)
        result.append(selected)
    return result


def _raw(row: dict[str, str], key: str) -> str:
    return row.get(key.lower(), "")


def create_data_set(
    rows: list[dict[str, str]], routing: list[RoutingEntry], reasons: list[ReasonEntry]
) -> NgRateDataSet:
    """NgRateDataSet.Create (raw text values, LineShift = MATERIALNAME + "_" + PRODUCTION_LINE)."""
    global _sequence
    _sequence += 1
    data_rows = []
    for row in rows:
        material = _raw(row, "MATERIALNAME")
        line = _raw(row, "PRODUCTION_LINE")
        data_rows.append(RawRow(
            material_name=material,
            production_line=line,
            line_shift=material + "_" + line,
            process_code=_raw(row, "PROCESSCODE"),
            process_name=_raw(row, "PROCESSNAME"),
            ng_name=_raw(row, "NGNAME"),
            qty_input=_raw(row, "QTYINPUT"),
            qty_ng=_raw(row, "QTYNG"),
            product_date=_raw(row, "PRODUCT_DATE"),
        ))
    handle = f"ngrate-data/{datetime.now():%Y%m%d-%H%M%S}-{_sequence}"
    return NgRateDataSet(handle=handle, rows=data_rows, routing=routing, reasons=reasons)


def _setting_rows(settings: dict[str, Any], key: str) -> list[dict[str, Any]]:
    value = settings.get(key)
    return list(value) if value else []


def load_routing_entries(settings: dict[str, Any], log: Callable[[str], None]) -> list[RoutingEntry]:
    """NgRateService.LoadRoutingEntries from settings["routingRows"] (the settings-DB RoutingTable)."""
    rows = _setting_rows(settings, "routingRows")
    if rows:
        log(f"Routing table from settings DB ({len(rows)} rows).")
        return [
            RoutingEntry(
                r.get("modelName") or "",
                r.get("processCode") or "",
                normalize_text(r.get("processName") or ""),
                normalize_text(r.get("processType") or ""),
            )
            for r in rows
        ]
    log("[WARN] No Routing data (settings DB empty, file not found).")
    return []


def load_reason_entries(settings: dict[str, Any], log: Callable[[str], None]) -> list[ReasonEntry]:
    """NgRateService.LoadReasonEntries from settings["reasonRows"] (the settings-DB ReasonTable)."""
    rows = _setting_rows(settings, "reasonRows")
    if rows:
        log(f"Reason table from settings DB ({len(rows)} rows).")
        return [
            ReasonEntry(
                normalize_text(r.get("processName") or ""),
                normalize_text(r.get("ngName") or ""),
                r.get("reason") or "",
            )
            for r in rows
        ]
    log("[WARN] No Reason data (settings DB empty, file not found).")
    return []


def _ms(started: float) -> int:
    return int((time.perf_counter() - started) * 1000)


def fetch_data_set(
    client: ToolClient,
    start: date,
    end: date,
    line_shift_filter: list[str],
    settings: dict[str, Any],
    log: Callable[[str], None],
) -> NgRateDataSet | None:
    """NgRateService.FetchAndSaveAsync with every day fetched (no cache); None when nothing came back."""
    started = time.perf_counter()
    selected = {v.strip() for v in line_shift_filter if v and v.strip()}
    log("[start] Initializing…")
    log("[start] Using local Routing/Reason tables.")

    days = (end - start).days + 1
    log(f"Date range: {start:%m/%d} – {end:%m/%d}  (server: {days} day(s) / cache: 0 day(s))")
    if selected:
        log(f"LineShift pre-filter: {n0(len(selected))} selected.")

    log(f"─── Server fetch  {start:%m/%d} – {end:%m/%d} ({days} day(s))")
    plants = list(settings.get("plants") or DEFAULT_PLANTS)
    log("Source: PLATFORM_API AI_TOOL_00055 view S (MES020210), plants " + " / ".join(plants) + ".")

    label = f"{start:%m/%d}" if start == end else f"{start:%m/%d} – {end:%m/%d}"
    log(f"Fetching {label}… (1/1)")
    per_plant: dict[str, list[dict[str, str]] | None] = {}
    for werks in plants:
        per_plant[werks] = fetch_plant_rows(client, werks, start, end, log)
    s, e = start.isoformat(), end.isoformat()

    def rows_text(rows):
        return "failed" if rows is None else f"{n0(len(rows))} rows"

    log(f"  API {s} ~ {e}: " + ", ".join(f"{w} {rows_text(per_plant[w])}" for w in plants))

    server_rows: list[dict[str, str]] = []
    for werks in plants:
        if per_plant[werks] is not None:
            server_rows.extend(per_plant[werks])
    log(f"Collected {n0(len(server_rows))} rows. Removing duplicates…")
    server_rows = remove_duplicates(server_rows)
    log(f"{n0(len(server_rows))} rows after deduplication.")

    fresh_rows = server_rows
    if selected:
        fresh_rows = [
            r for r in server_rows if _col(r, "MATERIALNAME") + "_" + _col(r, "PRODUCTION_LINE") in selected
        ]
        log(f"  Recent rows after LineShift filter: {n0(len(fresh_rows))}")

    if not fresh_rows:
        log("[ERROR] No data available for the selected date range.")
        return None

    build_started = time.perf_counter()
    routing = load_routing_entries(settings, log)
    reasons = load_reason_entries(settings, log)
    data = create_data_set(fresh_rows, routing, reasons)
    log(
        f"NG data ready in memory: {data.handle} ({n0(len(data.rows))} rows, "
        f"routing {n0(len(routing))}, reason {n0(len(reasons))}, {_ms(build_started)} ms)"
    )
    log(f"Done. Data: {data.handle}  (total {_ms(started)} ms since start)")
    return data
