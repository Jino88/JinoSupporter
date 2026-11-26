"""F-COST RAW pull + range report. Port of FCostService.BackfillRawAsync and FCostReportService, with the
SQLite store (FCostRawPulls / FCostRawRows / FCostRawColumns) replaced by an in-memory dict that lives for one
report run."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, timedelta
from typing import Callable

from pgl.models import ModelGroupRecord, SubGroupRecord
from pgl.tool_client import ToolClient

from . import gateway
from .dotnet import (
    fmt_n0,
    is_blank,
    iso_year_week,
    ordkey,
    upper,
)
from .models import (
    KIND_DAY,
    KIND_MONTH,
    KIND_WEEK,
    FCostColumnMeta,
    FCostMaterialBlock,
    FCostReport,
    FCostRow,
    FCostSubGroupAggregate,
    sum_doubles,
)

Log = Callable[[str], None]


@dataclass
class RawPull:
    """One successful day pull (what SaveRawSuccess stored)."""

    rows: list[FCostRow]
    columns: list[FCostColumnMeta]


@dataclass
class BackfillResult:
    attempted_days: int = 0
    fetched_days: int = 0
    skipped_days: int = 0
    failed_days: int = 0
    total_rows: int = 0
    failures: list[str] = field(default_factory=list)


def backfill_raw(client: ToolClient, start: date, end: date, log: Log) -> tuple[dict[str, RawPull], BackfillResult]:
    """FCostService.BackfillRawAsync for a store that starts empty: every day is fetched, none skipped."""
    pulls: dict[str, RawPull] = {}
    result = BackfillResult()
    total_days = (end - start).days + 1
    fetch_days = []
    ordinal = 0
    day = start
    while day <= end:
        ordinal += 1
        result.attempted_days += 1
        fetch_days.append((day, ordinal))
        day += timedelta(days=1)

    for day, ordinal in fetch_days:
        log(f"[{fmt_n0(ordinal)}/{fmt_n0(total_days)}] {day.isoformat()}: fetch")
        try:
            response = gateway.fetch_fcost(client, day)
            log(f"  F-Cost: {fmt_n0(len(response.rows))} rows · {len(response.columns)} column meta")
        except Exception as ex:  # BmesGateway.FetchFCostAsync swallows every failure and answers null
            log(f"[WARN] F-Cost API error: {ex}")
            result.failed_days += 1
            result.failures.append(f"{day.isoformat()}: fetch failed")
            continue
        pulls[day.isoformat()] = RawPull(response.rows, response.columns)
        result.fetched_days += 1
        result.total_rows += len(response.rows)
        log(f"{day.isoformat()}: saved {fmt_n0(len(response.rows))} rows")

    log(
        f"RAW backfill done: fetched={fmt_n0(result.fetched_days)}, "
        f"skipped={fmt_n0(result.skipped_days)}, failed={fmt_n0(result.failed_days)}"
    )
    return pulls, result


# --- report ---------------------------------------------------------------------------------


def generate_range_report(
    pulls: dict[str, RawPull], start: date, end: date, groups: list[ModelGroupRecord], log: Log
) -> FCostReport:
    """FCostReportService.GenerateRawRangeReportAsync."""
    log("Loading F-COST RAW range...")
    columns = build_period_columns(start, end)
    rows = _load_range_rows(pulls, start, end, columns)
    return _build_report(rows, columns, groups)


def build_period_columns(start: date, end: date) -> list[FCostColumnMeta]:
    columns: list[FCostColumnMeta] = []
    index = 1
    days = [start + timedelta(days=offset) for offset in range((end - start).days + 1)]

    for day in sorted(days, reverse=True):
        text = day.strftime("%Y%m%d")
        columns.append(FCostColumnMeta(index=index, code=text, header=day.strftime("%m-%d"), pdate=text))
        index += 1

    weeks = sorted({iso_year_week(d) for d in days}, reverse=True)
    for year, week in weeks:
        columns.append(FCostColumnMeta(
            index=index, code=f"{year}-{week:02d}", header=f"{year % 100:02d}-W{week:02d}", pdate=f"{year}{week:02d}"))
        index += 1

    months = sorted({date(d.year, d.month, 1) for d in days}, reverse=True)
    for month in months:
        columns.append(FCostColumnMeta(
            index=index, code=month.strftime("%Y%m"), header=month.strftime("%y-%m"), pdate=month.strftime("%Y%m")))
        index += 1
    return columns


@dataclass
class _Source:
    report_index: int
    query_date: str
    col_index: int


def _load_period_column_sources(
    pulls: dict[str, RawPull], start_iso: str, end_iso: str, report_columns: list[FCostColumnMeta]
) -> list[_Source]:
    sources: list[_Source] = []
    for i, col in enumerate(report_columns):
        if col.kind == KIND_DAY:
            try:
                day = date(int(col.pdate[0:4]), int(col.pdate[4:6]), int(col.pdate[6:8])) if (
                    len(col.pdate) == 8 and col.pdate.isascii() and col.pdate.isdigit()) else None
            except ValueError:
                day = None
            if day is None:
                continue
            qdate = day.isoformat()
            if qdate < start_iso or qdate > end_iso:
                continue
            pull = pulls.get(qdate)
            col_index = _find_exact_raw_column(pull, KIND_DAY, col.pdate)
            if col_index == 0:
                col_index = _find_first_raw_column(pull, KIND_DAY)
            if col_index > 0:
                sources.append(_Source(i, qdate, col_index))
            continue

        if col.kind in (KIND_WEEK, KIND_MONTH):
            # FindLatestRawPeriodColumn: newest query date in range that has this period.
            for qdate in sorted(pulls, reverse=True):
                if qdate < start_iso or qdate > end_iso:
                    continue
                matches = [c.index for c in pulls[qdate].columns if c.kind == col.kind and c.pdate == col.pdate]
                if matches:
                    sources.append(_Source(i, qdate, min(matches)))
                    break
    return sources


def _find_exact_raw_column(pull: RawPull | None, kind: str, pdate: str) -> int:
    if pull is None:
        return 0
    matches = [c.index for c in pull.columns if c.kind == kind and (c.pdate == pdate or c.code == pdate)]
    return min(matches) if matches else 0


def _find_first_raw_column(pull: RawPull | None, kind: str) -> int:
    if pull is None:
        return 0
    matches = [c.index for c in pull.columns if c.kind == kind]
    return min(matches) if matches else 0


def _range_group_key(r: FCostRow) -> str:
    return "\t".join([
        r.ztype, r.facco, r.werks, r.prdgr, r.modno, r.verid, r.abchg, r.cat01, r.matnr, r.assem, r.twsyn,
        r.zvalu, r.faccotx, r.prdgrtx, r.veridtx, r.modnotx, r.assemtx, r.abchgtx, r.mcodetx, r.matnrtx,
        r.ztypetx, r.tsort, r.zsort,
    ])


def _clone_for_range(source: FCostRow, column_count: int) -> FCostRow:
    clone = FCostRow(**{k: v for k, v in source.__dict__.items() if k not in ("cols", "values", "ztypetx")})
    clone.values = [0.0] * column_count  # CloneForRange does not copy ZTypeTx
    return clone


def _load_range_rows(
    pulls: dict[str, RawPull], start: date, end: date, report_columns: list[FCostColumnMeta]
) -> list[FCostRow]:
    start_iso, end_iso = start.isoformat(), end.isoformat()
    sources_by_date: dict[str, list[_Source]] = {}
    for source in _load_period_column_sources(pulls, start_iso, end_iso, report_columns):
        sources_by_date.setdefault(source.query_date, []).append(source)
    if not sources_by_date:
        return []

    by_key: dict[str, tuple[int, FCostRow]] = {}
    for qdate in sorted(pulls):
        if qdate < start_iso or qdate > end_iso:
            continue
        sources = sources_by_date.get(qdate)
        if sources is None:
            continue
        for row_no, raw in enumerate(pulls[qdate].rows, start=1):
            key = _range_group_key(raw)
            if key not in by_key:
                by_key[key] = (row_no, _clone_for_range(raw, len(report_columns)))
            entry_row = by_key[key][1]
            for source in sources:
                if entry_row.values is None or source.report_index < 0 or source.report_index >= len(entry_row.values):
                    continue
                entry_row.values[source.report_index] += _stored_col_value(raw, source.col_index)
    return [row for _, row in sorted(by_key.values(), key=lambda e: e[0])]


def _stored_col_value(row: FCostRow, col_index: int) -> float:
    return row.cols[col_index - 1] if 1 <= col_index <= 14 else 0.0


def _build_report(
    rows: list[FCostRow], columns: list[FCostColumnMeta], groups: list[ModelGroupRecord]
) -> FCostReport:
    total_block, per_material = _build_material_blocks(rows)
    per_material = sorted(per_material, key=lambda b: (-_material_sort_input(b), ordkey(b.display_name)))

    sub_groups: list[FCostSubGroupAggregate] = []
    unmapped: list[FCostMaterialBlock] = []
    if groups:
        sub_groups, unmapped = _build_sub_group_aggregates(per_material, groups, columns)
    return FCostReport(
        total=total_block,
        materials=per_material,
        sub_groups=sub_groups,
        unmapped_materials=unmapped,
        columns=columns,
        total_rows=len(rows),
    )


def _material_sort_input(block: FCostMaterialBlock) -> float:
    if block.input is not None and block.input.values:
        return sum_doubles(block.input.values)
    return block.input_total


def _is_total_row(row: FCostRow) -> bool:
    return (
        is_blank(row.matnr)
        and is_blank(row.modno)
        and is_blank(row.modnotx)
        and (is_blank(row.matnrtx) or upper(row.matnrtx.strip()) == "TOTAL")
    )


def _material_block_key(row: FCostRow) -> str:
    return "\t".join([
        row.facco, row.werks, row.prdgr, row.modno, row.verid, row.abchg, row.cat01, row.matnr, row.assem,
        row.twsyn, row.zvalu, row.faccotx, row.prdgrtx, row.veridtx, row.modnotx, row.assemtx, row.abchgtx,
        row.mcodetx, row.matnrtx,
    ])


def _create_material_block(row: FCostRow, is_total: bool) -> FCostMaterialBlock:
    mat_label = row.matnrtx if row.matnrtx else row.matnr if row.matnr else "(no material)"
    display = "Total (GN)" if is_total else (mat_label if not row.modnotx else f"{row.modnotx} / {mat_label}")
    return FCostMaterialBlock(
        display_name=display,
        product_group=row.prdgrtx,
        model_no=row.modnotx,
        material=row.matnr if not row.matnrtx else row.matnrtx,
        verid=row.veridtx,
    )


def _build_material_blocks(rows: list[FCostRow]) -> tuple[FCostMaterialBlock | None, list[FCostMaterialBlock]]:
    total_key = "__TOTAL__"
    blocks: dict[str, FCostMaterialBlock] = {}
    order: dict[str, int] = {}
    total_block: FCostMaterialBlock | None = None

    for i, row in enumerate(rows):
        ztype = upper(row.ztype.strip())
        if ztype not in ("INAMT", "FCOST", "FRATE"):
            continue
        is_total = _is_total_row(row)
        key = total_key if is_total else _material_block_key(row)
        if is_blank(key):
            key = "__ROW__" + str(i)

        block = blocks.get(key)
        if block is None:
            block = _create_material_block(row, is_total)
            blocks[key] = block
            order[key] = i
        if is_total and total_block is None:
            total_block = block

        if ztype == "INAMT":
            block.input = row
        elif ztype == "FCOST":
            block.cost = row
        else:
            block.rate = row

    per_material = [
        blocks[key]
        for key in sorted(blocks, key=lambda k: order.get(k, 1 << 31))
        if key != total_key and blocks[key] is not total_block
    ]
    return total_block, per_material


# (group, mid, key, display)
_Leaf = tuple[str, str, str, str]


def _collect_sub_leaves(
    group: ModelGroupRecord, mid, sub: SubGroupRecord, parent_path: str, ls_to_sub: dict[str, _Leaf]
) -> None:
    path = parent_path if not sub.name else (sub.name if not parent_path else f"{parent_path} / {sub.name}")
    if sub.line_shifts:
        sub_key = f"{group.name}::{mid.material}::{path}"
        sub_disp = sub.name if sub.name else path if path else mid.material
        for ls in sub.line_shifts:
            if not ls:
                continue
            # Last write wins; the lookup is OrdinalIgnoreCase.
            ls_to_sub[upper(ls)] = (group.name, mid.material, sub_key, sub_disp)
    for child in sub.sub_groups:
        _collect_sub_leaves(group, mid, child, path, ls_to_sub)


def _build_sub_group_aggregates(
    materials: list[FCostMaterialBlock], groups: list[ModelGroupRecord], columns: list[FCostColumnMeta]
) -> tuple[list[FCostSubGroupAggregate], list[FCostMaterialBlock]]:
    ls_to_sub: dict[str, _Leaf] = {}
    sub_accu: dict[str, FCostSubGroupAggregate] = {}
    numerators: dict[str, list[float]] = {}
    weights: dict[str, list[float]] = {}
    column_count = len(columns) if columns else 14

    for group in groups:
        for mid in group.mid_groups:
            for sub in mid.sub_groups:
                _collect_sub_leaves(group, mid, sub, "", ls_to_sub)

    unmapped: list[FCostMaterialBlock] = []
    for mat in materials:
        if mat.input is None:
            continue
        hit = ls_to_sub.get(upper(mat.input.join_key))
        if hit is None and mat.input.alt_join_key:
            hit = ls_to_sub.get(upper(mat.input.alt_join_key))
        if hit is None or not hit[2]:
            unmapped.append(mat)
            continue

        grp, mid_name, key, disp = hit
        agg = sub_accu.get(key)
        if agg is None:
            agg = FCostSubGroupAggregate(
                display=disp, group_name=grp, mid_group_name=mid_name, sub_group_key=key,
                input_by_col=[0.0] * column_count, cost_by_col=[0.0] * column_count,
                source_rate_by_col=[0.0] * column_count,
            )
            sub_accu[key] = agg
            numerators[key] = [0.0] * column_count
            weights[key] = [0.0] * column_count
        numerator, weight = numerators[key], weights[key]
        for i in range(1, column_count + 1):
            inp = mat.input.get_col(i)
            cost = mat.cost.get_col(i) if mat.cost is not None else 0.0
            rate = mat.rate.get_col(i) if mat.rate is not None else 0.0
            agg.input_by_col[i - 1] += inp
            agg.cost_by_col[i - 1] += cost
            numerator[i - 1] += inp * rate
            weight[i - 1] += inp
        agg.matched_material_count += 1

    for agg in sub_accu.values():
        numerator, weight = numerators[agg.sub_group_key], weights[agg.sub_group_key]
        count = min(len(agg.source_rate_by_col), column_count)
        for i in range(count):
            if weight[i] > 0:
                agg.source_rate_by_col[i] = numerator[i] / weight[i]
            elif agg.input_by_col[i] > 0:
                agg.source_rate_by_col[i] = agg.cost_by_col[i] / agg.input_by_col[i] * 100.0
            else:
                agg.source_rate_by_col[i] = 0.0

    sort_col = _previous_week_column_index0(columns)

    def sort_key(a: FCostSubGroupAggregate):
        rates = a.rate_by_col
        first = rates[sort_col] if 0 <= sort_col < len(rates) else 0
        second = rates[7] if len(rates) > 7 else 0
        return (-first, -second, ordkey(a.display))

    return sorted(sub_accu.values(), key=sort_key), unmapped


def _previous_week_column_index0(columns: list[FCostColumnMeta]) -> int:
    if not columns:
        return -1
    week_idx = sorted(c.index - 1 for c in columns if c.kind == KIND_WEEK)
    if len(week_idx) >= 2:
        return week_idx[1]
    if len(week_idx) == 1:
        return week_idx[0]
    return -1
