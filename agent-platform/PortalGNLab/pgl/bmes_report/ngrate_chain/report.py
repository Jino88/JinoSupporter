"""NG Rate pivot report (port of the parts of NgRateReportService the Daily / Cause / Weekly tabs read).

Not ported, because no tab reads them: Top10Process, Top10Ng, InputQtyRows, NgQtyRows and
ComputeGroupRawQty (they only feed the stand-alone NG Rate page). Everything that decides a
Daily / Cause / Weekly number is here: period columns, process-type mapping, per-group summaries
(plain and weighted), raw group Input/NG maps, reason rows and the (LineShift|Group)×Process×NG
detail aggregation.
"""
from __future__ import annotations

import time
from dataclasses import dataclass, field
from datetime import date
from typing import Callable

from ..contracts import SummaryPivotRow
from .common import calc_ppm, culture_key, n0, normalize_text, nsum, parse_qty, process_type_order
from .fetch import NgRateDataSet, OrgRow
from .periods import (
    PeriodColumn,
    build_requested_period_columns,
    cols_from_keys,
    expand_period_for_week_and_month,
    format_date_header,
    format_month_header,
    format_week_header,
    get_month_key,
    get_week_key,
    iso,
)

Log = Callable[[str], None]
OTHER_REASON = "Other"


@dataclass
class GroupPivotRow:
    group_name: str
    ppm: dict[str, float]


@dataclass
class ReasonRow:
    reason: str
    no: int = 0
    is_total: bool = False
    process_type: str = ""
    process_name: str = ""
    ng_name: str = ""
    ppm: dict[str, float] = field(default_factory=dict)
    groups: list[GroupPivotRow] = field(default_factory=list)


@dataclass
class LineShiftNgDetail:
    line_shift: str  # the LineShift, or the group key for the grouped variant
    process_type: str
    process_name: str
    ng_name: str
    date_ppm: dict[str, float]
    week_ppm: dict[str, float]
    month_ppm: dict[str, float]


@dataclass
class LineShiftNgReport:
    date_cols: list[PeriodColumn] = field(default_factory=list)
    week_cols: list[PeriodColumn] = field(default_factory=list)
    month_cols: list[PeriodColumn] = field(default_factory=list)
    details: list[LineShiftNgDetail] = field(default_factory=list)


@dataclass
class NgRateReport:
    date_cols: list[PeriodColumn] = field(default_factory=list)
    week_cols: list[PeriodColumn] = field(default_factory=list)
    month_cols: list[PeriodColumn] = field(default_factory=list)
    summary: list[SummaryPivotRow] = field(default_factory=list)
    reason_rows: list[ReasonRow] = field(default_factory=list)
    total_rows: int = 0
    model_filter: list[str] = field(default_factory=list)
    group_names: list[str] = field(default_factory=list)
    # group name → summary by process type (TOTAL row first)
    group_summary: dict[str, list[SummaryPivotRow]] = field(default_factory=dict)
    # (process type, process name, NG name, group, period key) → (input, ng)
    group_raw_in: dict[tuple[str, str, str, str, str], tuple[float, float]] = field(default_factory=dict)


@dataclass
class RequestSnapshot:
    ds: NgRateDataSet
    range_start: date | None
    range_end_exclusive: date | None
    rows: list[OrgRow]
    process_type_lookup: dict[tuple[str, str, str], str]


def _ms(started: float) -> str:
    return n0(int((time.perf_counter() - started) * 1000))


# ── Data access (LoadOrginalRows / LoadProcessTypeLookup / LoadReasonLookup) ─────────


def _add_process_type_lookup(lookup, material: str, code: str, name: str, process_type: str) -> None:
    pt = normalize_text(process_type)
    if pt.strip() == "":
        return
    mat, code, name = normalize_text(material), normalize_text(code), normalize_text(name)
    if code == "" or name == "":
        return
    if mat != "":
        lookup.setdefault((mat, code, name), pt)
    lookup.setdefault(("", code, name), pt)


def load_process_type_lookup(ds: NgRateDataSet) -> dict[tuple[str, str, str], str]:
    lookup: dict[tuple[str, str, str], str] = {}
    for row in ds.routing:
        _add_process_type_lookup(lookup, row.model_name, row.process_code, row.process_name, row.process_type)
    return lookup


def load_reason_lookup(ds: NgRateDataSet) -> dict[str, str]:
    """(ProcessName, NgName) → Reason, case-insensitive like the OrdinalIgnoreCase dictionary."""
    lookup: dict[str, str] = {}
    for reason in ds.reasons:
        if reason.process_name != "" and reason.ng_name != "":
            lookup.setdefault((reason.process_name + "\0" + reason.ng_name).upper(), reason.reason)
    return lookup


def load_orginal_rows(
    ds: NgRateDataSet,
    model_filter: set[str] | None,
    start: date | None = None,
    end_exclusive: date | None = None,
) -> list[OrgRow]:
    has_range = start is not None and end_exclusive is not None and end_exclusive > start
    start_text = iso(start) if has_range else ""
    end_text = iso(end_exclusive) if has_range else ""
    rows: list[OrgRow] = []
    for row in ds.rows:
        if has_range and (row.product_date < start_text or row.product_date >= end_text):
            continue
        if model_filter is not None and row.line_shift not in model_filter:
            continue
        rows.append(OrgRow(
            material_name=row.material_name,
            line_shift=row.line_shift,
            process_code=row.process_code,
            process_name=normalize_text(row.process_name),
            ng_name=normalize_text(row.ng_name),
            qty_input=parse_qty(row.qty_input),
            qty_ng=parse_qty(row.qty_ng),
            product_date=row.product_date,
        ))
    return rows


def apply_process_type_mapping(rows, lookup, only: set[str] | None = None) -> None:
    for r in rows:
        if only is not None and r.line_shift not in only:
            continue
        if r.process_type != "":
            continue
        material = normalize_text(r.material_name)
        code = normalize_text(r.process_code)
        name = normalize_text(r.process_name)
        found = lookup.get((material, code, name))
        if found is None:
            found = lookup.get(("", code, name))
        if found is not None:
            r.process_type = found


def create_request_snapshot(
    ds: NgRateDataSet, start: date | None, end: date | None, progress: Log
) -> RequestSnapshot:
    expanded = expand_period_for_week_and_month(start, end)
    progress("Loading ProcessType lookup (request snapshot)")
    t = time.perf_counter()
    lookup = load_process_type_lookup(ds)
    progress(f"ProcessType lookup rows={n0(len(lookup))} ({_ms(t)} ms)")
    progress("Loading OrginalTable (request snapshot)")
    t = time.perf_counter()
    rows = load_orginal_rows(ds, None, *(expanded or (None, None)))
    progress(f"OrginalTable rows={n0(len(rows))} ({_ms(t)} ms)")
    t = time.perf_counter()
    apply_process_type_mapping(rows, lookup)
    progress(f"ProcessType mapping rows={n0(len(rows))} ({_ms(t)} ms)")
    return RequestSnapshot(ds, *(expanded or (None, None)), rows, lookup)


def _snapshot_covers(snapshot: RequestSnapshot, ds: NgRateDataSet, start: date | None, end: date | None) -> bool:
    if snapshot.ds is not ds:
        return False
    requested = expand_period_for_week_and_month(start, end)
    if requested is None:
        return snapshot.range_start is None and snapshot.range_end_exclusive is None
    return (
        snapshot.range_start is not None
        and snapshot.range_end_exclusive is not None
        and snapshot.range_start <= requested[0]
        and snapshot.range_end_exclusive >= requested[1]
    )


# ── Aggregation helpers ──────────────────────────────────────────────────────────


def _date_key(r: OrgRow) -> str:
    return r.product_date


def _week_key(r: OrgRow) -> str:
    return get_week_key(r.product_date)


def _month_key(r: OrgRow) -> str:
    return get_month_key(r.product_date)


def _sums(rows) -> tuple[float, float]:
    """(Σ input, Σ ng) of OrgRows in order."""
    i = n = 0.0
    for r in rows:
        i += r.qty_input
        n += r.qty_ng
    return i, n


def build_combo_ppm(rows, key_of) -> dict[tuple[str, str, str, str], float]:
    """BuildComboPpm: PPM per (ProcessType, ProcessName, NgName, PeriodKey)."""
    groups: dict[tuple, list[OrgRow]] = {}
    for r in rows:
        key = key_of(r)
        if key == "":
            continue
        groups.setdefault((r.process_type, r.process_name, r.ng_name, key), []).append(r)
    return {k: calc_ppm(*_sums(g)) for k, g in groups.items()}


def _period_dict(date_cols, week_cols, month_cols, get_date, get_week, get_month) -> dict[str, float]:
    result: dict[str, float] = {}
    for c in date_cols:
        result[c.key] = get_date(c.key)
    for c in week_cols:
        result[c.key] = get_week(c.key)
    for c in month_cols:
        result[c.key] = get_month(c.key)
    return result


def _groups_of(mapping: dict[str, list[str]], line_shift: str) -> list[str]:
    found = mapping.get(line_shift)
    return found if found else [line_shift]


def build_group_ng_raw(rows, ls_to_groups, key_of) -> dict[tuple[str, str, str, str, str], tuple[float, float]]:
    """BuildGroupNgRaw: (PT, PN, NG, Group, Period) → (Σ input, Σ ng)."""
    acc: dict[tuple, list[float]] = {}
    for r in rows:
        key = key_of(r)
        if key == "":
            continue
        for g in _groups_of(ls_to_groups, r.line_shift):
            cell = acc.setdefault((r.process_type, r.process_name, r.ng_name, g, key), [0.0, 0.0])
            cell[0] += r.qty_input
            cell[1] += r.qty_ng
    return {k: (v[0], v[1]) for k, v in acc.items()}


def build_group_process_raw(rows, ls_to_groups, key_of) -> dict[tuple[str, str, str, str], float]:
    """BuildGroupProcessRaw: PPM per NgName first, then summed → (PT, PN, Group, Period) → ppm."""
    acc: dict[tuple, list[float]] = {}
    for r in rows:
        key = key_of(r)
        if key == "":
            continue
        for g in _groups_of(ls_to_groups, r.line_shift):
            cell = acc.setdefault((r.process_type, r.process_name, g, key, r.ng_name), [0.0, 0.0])
            cell[0] += r.qty_input
            cell[1] += r.qty_ng
    result: dict[tuple, float] = {}
    for (pt, pn, g, k, _ng), (i, n) in acc.items():
        key = (pt, pn, g, k)
        result[key] = result.get(key, 0.0) + calc_ppm(i, n)
    return result


def _merge_group_raw_in(*maps):
    result: dict = {}
    for m in maps:
        for key, value in m.items():
            result[key] = value
    return result


def _ordered_types(types) -> list[str]:
    distinct = {t for t in types if t != ""}
    return sorted(distinct, key=lambda t: (process_type_order(t), culture_key(t)))


def compute_summary(by_date, by_week, by_month, date_cols, week_cols, month_cols) -> list[SummaryPivotRow]:
    """ComputeSummary: TOTAL row, then one row per process type (SUB, MAIN, FUNCTION, VISUAL, others)."""

    def pt_map(combos):
        acc: dict[tuple[str, str], float] = {}
        for (pt, _pn, _ng, key), ppm in combos.items():
            acc[(pt, key)] = acc.get((pt, key), 0.0) + ppm
        return acc

    def total_map(combos):
        acc: dict[str, float] = {}
        for (_pt, _pn, _ng, key), ppm in combos.items():
            acc[key] = acc.get(key, 0.0) + ppm
        return acc

    date_pt, week_pt, month_pt = pt_map(by_date), pt_map(by_week), pt_map(by_month)
    date_total, week_total, month_total = total_map(by_date), total_map(by_week), total_map(by_month)
    result = [SummaryPivotRow(
        process_type="TOTAL",
        is_total=True,
        ppm=_period_dict(
            date_cols, week_cols, month_cols,
            lambda d: date_total.get(d, 0.0), lambda w: week_total.get(w, 0.0), lambda m: month_total.get(m, 0.0),
        ),
    )]
    types = _ordered_types(
        [k[0] for k in by_date] + [k[0] for k in by_week] + [k[0] for k in by_month]
    )
    for pt in types:
        result.append(SummaryPivotRow(
            process_type=pt,
            is_total=False,
            ppm=_period_dict(
                date_cols, week_cols, month_cols,
                lambda d: date_pt.get((pt, d), 0.0),
                lambda w: week_pt.get((pt, w), 0.0),
                lambda m: month_pt.get((pt, m), 0.0),
            ),
        ))
    return result


def compute_group_summary(group_names, date_gp, week_gp, month_gp, date_cols, week_cols, month_cols):
    """ComputeGroupSummary (plain): per group, process-type rows summed over process names and NG names."""

    def by_group(raw):
        index: dict[str, dict[tuple[str, str], float]] = {}
        for (pt, _pn, g, k), value in raw.items():
            cell = index.setdefault(g, {})
            cell[(pt, k)] = cell.get((pt, k), 0.0) + value
        return index

    date_idx, week_idx, month_idx = by_group(date_gp), by_group(week_gp), by_group(month_gp)
    result: dict[str, list[SummaryPivotRow]] = {}
    for grp in group_names:
        date_pt, week_pt, month_pt = date_idx.get(grp, {}), week_idx.get(grp, {}), month_idx.get(grp, {})
        types = _ordered_types([k[0] for k in date_pt] + [k[0] for k in week_pt] + [k[0] for k in month_pt])
        summary = [
            SummaryPivotRow(
                process_type=pt,
                is_total=False,
                ppm=_period_dict(
                    date_cols, week_cols, month_cols,
                    lambda d: date_pt.get((pt, d), 0.0),
                    lambda w: week_pt.get((pt, w), 0.0),
                    lambda m: month_pt.get((pt, m), 0.0),
                ),
            )
            for pt in types
        ]
        total: dict[str, float] = {}
        for row in summary:
            for k, v in row.ppm.items():
                total[k] = total.get(k, 0.0) + v
        summary.insert(0, SummaryPivotRow(process_type="TOTAL", is_total=True, ppm=total))
        result[grp] = summary
    return result


def _weighted_maps(raw):
    """BuildWeightedGroupPpmMaps: ppm per raw (Σng/Σinput) cell, positive ones only."""
    by_pt: dict[tuple[str, str, str], float] = {}
    total: dict[tuple[str, str], float] = {}
    for (pt, _pn, _ng, g, k), (i, n) in raw.items():
        ppm = calc_ppm(i, n)
        if ppm <= 0:
            continue
        by_pt[(g, pt, k)] = by_pt.get((g, pt, k), 0.0) + ppm
        total[(g, k)] = total.get((g, k), 0.0) + ppm
    return by_pt, total


def compute_weighted_group_summary(group_names, date_raw, week_raw, month_raw, date_cols, week_cols, month_cols):
    """ComputeWeightedGroupSummary: PPM = Σng/Σinput per (PT, PN, NG, group, period), then summed."""
    date_w, week_w, month_w = _weighted_maps(date_raw), _weighted_maps(week_raw), _weighted_maps(month_raw)
    types_by_group: dict[str, set[str]] = {}
    for by_pt, _total in (date_w, week_w, month_w):
        for (g, pt, _k) in by_pt:
            if g != "" and pt != "":
                types_by_group.setdefault(g, set()).add(pt)
    result: dict[str, list[SummaryPivotRow]] = {}
    for grp in group_names:
        types = sorted(types_by_group.get(grp, ()), key=lambda t: (process_type_order(t), t))
        summary = [SummaryPivotRow(
            process_type="TOTAL",
            is_total=True,
            ppm=_period_dict(
                date_cols, week_cols, month_cols,
                lambda d: date_w[1].get((grp, d), 0.0),
                lambda w: week_w[1].get((grp, w), 0.0),
                lambda m: month_w[1].get((grp, m), 0.0),
            ),
        )]
        for pt in types:
            summary.append(SummaryPivotRow(
                process_type=pt,
                is_total=False,
                ppm=_period_dict(
                    date_cols, week_cols, month_cols,
                    lambda d: date_w[0].get((grp, pt, d), 0.0),
                    lambda w: week_w[0].get((grp, pt, w), 0.0),
                    lambda m: month_w[0].get((grp, pt, m), 0.0),
                ),
            ))
        result[grp] = summary
    return result


def _previous_week_sort_ppm(week_cols, value_of) -> float:
    """PreviousWeekSortPpm: the newest week is incomplete, so start at the one before it."""
    if not week_cols:
        return 0.0
    start = 1 if len(week_cols) >= 2 else 0
    for col in week_cols[start:]:
        value = value_of(col.key)
        if value > 0:
            return value
    return 0.0


def build_reason_rows(rows, reason_lookup, ls_to_groups, date_cols, week_cols, month_cols) -> list[ReasonRow]:
    """BuildReasonRows: per Reason a TOTAL row then its (PT, PN, NG) rows by previous-week PPM."""
    if not date_cols:
        return []
    date_keys = {c.key for c in date_cols}

    def reason_of(row: OrgRow) -> str:
        reason = reason_lookup.get((row.process_name + "\0" + row.ng_name).upper(), "")
        return OTHER_REASON if reason.strip() == "" else reason

    tagged = [
        (r, reason_of(r), g)
        for r in rows
        if r.product_date in date_keys
        for g in _groups_of(ls_to_groups, r.line_shift)
    ]

    def aggregate(key_of) -> dict[tuple, tuple[float, float]]:
        acc: dict[tuple, list[float]] = {}
        for r, reason, g in tagged:
            cell = acc.setdefault(key_of(r, reason, g), [0.0, 0.0])
            cell[0] += r.qty_input
            cell[1] += r.qty_ng
        return {k: (v[0], v[1]) for k, v in acc.items()}

    agg_date = aggregate(lambda r, re_, g: (re_, r.process_type, r.process_name, r.ng_name, r.product_date))
    agg_week = aggregate(lambda r, re_, g: (re_, r.process_type, r.process_name, r.ng_name, get_week_key(r.product_date)))
    agg_month = aggregate(lambda r, re_, g: (re_, r.process_type, r.process_name, r.ng_name, get_month_key(r.product_date)))
    grp_date = aggregate(lambda r, re_, g: (re_, r.process_type, r.process_name, r.ng_name, g, r.product_date))
    grp_week = aggregate(lambda r, re_, g: (re_, r.process_type, r.process_name, r.ng_name, g, get_week_key(r.product_date)))
    grp_month = aggregate(lambda r, re_, g: (re_, r.process_type, r.process_name, r.ng_name, g, get_month_key(r.product_date)))

    groups_by_combo: dict[tuple[str, str, str, str], set[str]] = {}
    for table in (grp_date, grp_week, grp_month):
        for k in table:
            if k[4] != "":
                groups_by_combo.setdefault((k[0], k[1], k[2], k[3]), set()).add(k[4])

    def to_ppm(cell: tuple[float, float]) -> float:
        return calc_ppm(cell[0], cell[1])

    zero = (0.0, 0.0)
    combos_by_reason: dict[str, list[tuple[str, str, str]]] = {}
    for (reason, pt, pn, ng, _k) in agg_date:
        combos = combos_by_reason.setdefault(reason, [])
        if (pt, pn, ng) not in combos:
            combos.append((pt, pn, ng))

    reason_groups = []
    for reason, combos in combos_by_reason.items():
        total = _previous_week_sort_ppm(
            week_cols,
            lambda key: nsum(to_ppm(agg_week.get((reason, pt, pn, ng, key), zero)) for (pt, pn, ng) in combos),
        )
        reason_groups.append((reason, total))
    reason_groups.sort(key=lambda x: (1 if x[0].upper() == OTHER_REASON.upper() else 0, -x[1]))

    result: list[ReasonRow] = []
    for reason, _ in reason_groups:
        scored = [
            (pt, pn, ng, _previous_week_sort_ppm(
                week_cols, lambda key: to_ppm(agg_week.get((reason, pt, pn, ng, key), zero))))
            for (pt, pn, ng) in combos_by_reason[reason]
        ]
        combos = sorted(scored, key=lambda c: -c[3])

        result.append(ReasonRow(
            reason=reason,
            is_total=True,
            ppm=_period_dict(
                date_cols, week_cols, month_cols,
                lambda d: nsum(to_ppm(agg_date.get((reason, c[0], c[1], c[2], d), zero)) for c in combos),
                lambda w: nsum(to_ppm(agg_week.get((reason, c[0], c[1], c[2], w), zero)) for c in combos),
                lambda m: nsum(to_ppm(agg_month.get((reason, c[0], c[1], c[2], m), zero)) for c in combos),
            ),
        ))
        for i, (pt, pn, ng, _total) in enumerate(combos):
            group_names = sorted(groups_by_combo.get((reason, pt, pn, ng), ()))
            groups = [
                GroupPivotRow(
                    grp,
                    _period_dict(
                        date_cols, week_cols, month_cols,
                        lambda d: to_ppm(grp_date.get((reason, pt, pn, ng, grp, d), zero)),
                        lambda w: to_ppm(grp_week.get((reason, pt, pn, ng, grp, w), zero)),
                        lambda m: to_ppm(grp_month.get((reason, pt, pn, ng, grp, m), zero)),
                    ),
                )
                for grp in group_names
            ]
            result.append(ReasonRow(
                reason=reason,
                no=i + 1,
                process_type=pt,
                process_name=pn,
                ng_name=ng,
                ppm=_period_dict(
                    date_cols, week_cols, month_cols,
                    lambda d: to_ppm(agg_date.get((reason, pt, pn, ng, d), zero)),
                    lambda w: to_ppm(agg_week.get((reason, pt, pn, ng, w), zero)),
                    lambda m: to_ppm(agg_month.get((reason, pt, pn, ng, m), zero)),
                ),
                groups=groups,
            ))
    return result


# ── Report generation ────────────────────────────────────────────────────────────


def generate_report(
    ds: NgRateDataSet,
    model_line_shifts: list[str],
    group_names: list[str],
    ls_to_groups: dict[str, list[str]],
    progress: Log,
    requested_start: date | None = None,
    requested_end: date | None = None,
    summary_only: bool = False,
    weighted_group_summary: bool = False,
    snapshot: RequestSnapshot | None = None,
) -> NgRateReport:
    """GenerateReportCore (the Top10 / Input / NG quantity parts are not built, see the module doc)."""
    model_set = set(model_line_shifts) if model_line_shifts else None
    total_started = time.perf_counter()
    requested_cols = build_requested_period_columns(requested_start, requested_end)

    progress("Loading ProcessType lookup…")
    t = time.perf_counter()
    use_snapshot = snapshot is not None and _snapshot_covers(snapshot, ds, requested_start, requested_end)
    pt_lookup = snapshot.process_type_lookup if use_snapshot else load_process_type_lookup(ds)
    progress(f"ProcessType lookup rows={n0(len(pt_lookup))} ({_ms(t)} ms)")

    progress("Loading OrginalTable…")
    t = time.perf_counter()
    load_range = expand_period_for_week_and_month(requested_start, requested_end)
    org_rows = snapshot.rows if use_snapshot else load_orginal_rows(ds, model_set, *(load_range or (None, None)))
    progress(f"OrginalTable rows={n0(len(org_rows))} ({_ms(t)} ms)")
    source_rows = [r for r in org_rows if r.line_shift in model_set] if use_snapshot and model_set is not None else org_rows
    if not org_rows:
        report = NgRateReport(model_filter=model_line_shifts, group_names=group_names)
        if requested_cols is not None:
            report.date_cols, report.week_cols, report.month_cols = requested_cols
        return report

    if not use_snapshot:
        apply_process_type_mapping(org_rows, pt_lookup)

    progress("Pre-aggregating by period…")
    t = time.perf_counter()
    by_date = build_combo_ppm(source_rows, _date_key)
    by_week = build_combo_ppm(source_rows, _week_key)
    by_month = build_combo_ppm(source_rows, _month_key)

    date_cols = requested_cols[0] if requested_cols else cols_from_keys((k[3] for k in by_date), format_date_header)
    week_cols = requested_cols[1] if requested_cols else cols_from_keys((k[3] for k in by_week), format_week_header)
    month_cols = requested_cols[2] if requested_cols else cols_from_keys((k[3] for k in by_month), format_month_header)
    progress(f"  {len(date_cols)} dates · {len(week_cols)} weeks · {len(month_cols)} months")
    progress(
        f"Period aggregation dates={n0(len(date_cols))}, weeks={n0(len(week_cols))}, "
        f"months={n0(len(month_cols))} ({_ms(t)} ms)"
    )

    progress("Computing Summary…")
    t = time.perf_counter()
    summary = compute_summary(by_date, by_week, by_month, date_cols, week_cols, month_cols)
    progress(f"Summary complete ({_ms(t)} ms)")

    t = time.perf_counter()
    progress("Computing group summaries..." if summary_only else "Computing group summary base...")
    needs_group_process_raw = not summary_only or not weighted_group_summary
    date_gp = build_group_process_raw(source_rows, ls_to_groups, _date_key) if needs_group_process_raw else {}
    week_gp = build_group_process_raw(source_rows, ls_to_groups, _week_key) if needs_group_process_raw else {}
    month_gp = build_group_process_raw(source_rows, ls_to_groups, _month_key) if needs_group_process_raw else {}
    needs_group_raw = weighted_group_summary or not summary_only
    date_gn = build_group_ng_raw(source_rows, ls_to_groups, _date_key) if needs_group_raw else {}
    week_gn = build_group_ng_raw(source_rows, ls_to_groups, _week_key) if needs_group_raw else {}
    month_gn = build_group_ng_raw(source_rows, ls_to_groups, _month_key) if needs_group_raw else {}
    if group_names:
        if weighted_group_summary:
            group_summary = compute_weighted_group_summary(
                group_names, date_gn, week_gn, month_gn, date_cols, week_cols, month_cols)
        else:
            group_summary = compute_group_summary(
                group_names, date_gp, week_gp, month_gp, date_cols, week_cols, month_cols)
    else:
        group_summary = {}
    group_raw_in = _merge_group_raw_in(date_gn, week_gn, month_gn) if needs_group_raw else {}
    progress(f"Group aggregation complete ({_ms(t)} ms)")

    report = NgRateReport(
        date_cols=date_cols,
        week_cols=week_cols,
        month_cols=month_cols,
        summary=summary,
        total_rows=len(org_rows),
        model_filter=model_line_shifts,
        group_names=group_names,
        group_summary=group_summary,
        group_raw_in=group_raw_in,
    )
    if summary_only:
        progress(f"Report complete ({_ms(total_started)} ms total).")
        return report

    progress("Computing group detail rows…")
    detail_started = time.perf_counter()
    progress(
        f"  [Group detail] Source rows={n0(len(org_rows))}, groups={n0(len(group_names))}, "
        f"dates={n0(len(date_cols))}, weeks={n0(len(week_cols))}, months={n0(len(month_cols))}"
    )
    t = time.perf_counter()
    progress("  [Group detail] Loading Reason lookup...")
    reason_lookup = load_reason_lookup(ds)
    progress(f"  [Group detail] Reason lookup rows={n0(len(reason_lookup))} ({_ms(t)} ms)")
    t = time.perf_counter()
    progress("  [Group detail] Building Reason rows...")
    report.reason_rows = build_reason_rows(source_rows, reason_lookup, ls_to_groups, date_cols, week_cols, month_cols)
    progress(
        f"  [Group detail] Reason rows={n0(len(report.reason_rows))}, "
        f"reason groups={n0(sum(1 for r in report.reason_rows if r.is_total))} ({_ms(t)} ms)"
    )
    t = time.perf_counter()
    progress(
        f"  [Group detail] Merging raw group maps: date={n0(len(date_gn))}, "
        f"week={n0(len(week_gn))}, month={n0(len(month_gn))}"
    )
    progress(
        f"  [Group detail] Raw map entries={n0(len(group_raw_in))} "
        f"({_ms(t)} ms, total {_ms(detail_started)} ms)"
    )
    progress(f"Report complete ({_ms(total_started)} ms total).")
    return report


# ── Per-(LineShift | Group) × Process × NG detail ────────────────────────────────


def _details(rows, group_key_of):
    groups: dict[tuple[str, str, str, str], list[OrgRow]] = {}
    for r in rows:
        key = group_key_of(r)
        if key is None:
            continue
        groups.setdefault((key, r.process_type, r.process_name, r.ng_name), []).append(r)

    def ppm_by(group_rows, key_of) -> dict[str, float]:
        by_key: dict[str, list[OrgRow]] = {}
        for r in group_rows:
            k = key_of(r)
            if k != "":
                by_key.setdefault(k, []).append(r)
        return {k: calc_ppm(*_sums(v)) for k, v in by_key.items()}

    details = []
    for (key, pt, pn, ng), group_rows in groups.items():
        details.append(LineShiftNgDetail(
            line_shift=key,
            process_type=pt,
            process_name=pn,
            ng_name=ng,
            date_ppm=ppm_by(group_rows, _date_key),
            week_ppm=ppm_by(group_rows, _week_key),
            month_ppm=ppm_by(group_rows, _month_key),
        ))
    return details


def _detail_report(ds, model_set, start, end, snapshot, label, group_key_of, combo_label, progress) -> LineShiftNgReport:
    progress(f"Loading ProcessType lookup ({label})…")
    use_snapshot = snapshot is not None and _snapshot_covers(snapshot, ds, start, end)
    pt_lookup = snapshot.process_type_lookup if use_snapshot else load_process_type_lookup(ds)
    progress(f"Loading OrginalTable ({label})…")
    load_range = expand_period_for_week_and_month(start, end)
    org_rows = snapshot.rows if use_snapshot else load_orginal_rows(ds, model_set, *(load_range or (None, None)))
    if not org_rows:
        return LineShiftNgReport()
    source_rows = [r for r in org_rows if model_set is None or r.line_shift in model_set] if use_snapshot else org_rows
    apply_process_type_mapping(org_rows, pt_lookup, only=model_set if use_snapshot else None)

    progress(f"Aggregating by ({combo_label[0]}, Process, NG)…")
    details = _details(source_rows, group_key_of(source_rows))

    requested = build_requested_period_columns(start, end)
    date_cols = requested[0] if requested else cols_from_keys((k for d in details for k in d.date_ppm), format_date_header)
    week_cols = requested[1] if requested else cols_from_keys((k for d in details for k in d.week_ppm), format_week_header)
    month_cols = requested[2] if requested else cols_from_keys((k for d in details for k in d.month_ppm), format_month_header)
    progress(f"  {n0(len(details))} ({combo_label[1]}×Process×NG) combos.")
    return LineShiftNgReport(date_cols, week_cols, month_cols, details)


def compute_line_shift_ng_details(
    ds: NgRateDataSet, line_shifts: list[str], progress: Log,
    start: date | None = None, end: date | None = None, snapshot: RequestSnapshot | None = None,
) -> LineShiftNgReport:
    """ComputeLineShiftNgDetails."""
    model_set = set(line_shifts) if line_shifts else None
    return _detail_report(
        ds, model_set, start, end, snapshot, "LS×NG detail",
        lambda rows: (lambda r: r.line_shift if r.line_shift != "" else None),
        ("LineShift", "LS"), progress,
    )


def compute_grouped_ng_details(
    ds: NgRateDataSet, line_shift_to_group: dict[str, str], progress: Log,
    start: date | None = None, end: date | None = None, snapshot: RequestSnapshot | None = None,
) -> LineShiftNgReport:
    """ComputeGroupedNgDetails: LineShiftNgDetail.line_shift holds the group key."""
    if not line_shift_to_group:
        return LineShiftNgReport()
    model_set = set(line_shift_to_group)
    return _detail_report(
        ds, model_set, start, end, snapshot, "grouped NG detail",
        lambda rows: (lambda r: line_shift_to_group.get(r.line_shift)),
        ("Group", "Group"), progress,
    )
