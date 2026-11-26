"""Unit tests of the ported pieces that the scenario files do not reach (C# file:line in the comments)."""
from __future__ import annotations

from datetime import date
from decimal import Decimal

import pytest

from pgl.bmes_report.contracts import NgRateTrend, SummaryPivotRow
from pgl.bmes_report.fcost_chain import core_parts, dataset, gateway, raw_breakdown, report
from pgl.bmes_report.fcost_chain.dotnet import digits_of, parse_double, parse_double_thousands
from pgl.bmes_report.fcost_chain.models import FCostColumnMeta, FCostReport
from pgl.models import MidGroupRecord, ModelGroupRecord, SubGroupRecord
from pgl.tool_client import FixtureToolClient, ToolResult, ToolResultSet


def result_of(*sets: tuple[list[str], list[list]]) -> ToolResult:
    return ToolResult("AI_TOOL_00001", "S", "", [ToolResultSet(c, r) for c, r in sets])


# --- period columns (FCostReportService.BuildPeriodColumns) ---------------------------------


def test_period_columns_use_iso_week_year_at_the_year_boundary():
    columns = report.build_period_columns(date(2025, 12, 29), date(2026, 1, 4))
    assert [c.code for c in columns[:7]] == ["20260104", "20260103", "20260102", "20260101", "20251231",
                                             "20251230", "20251229"]
    # 2025-12-29 .. 2026-01-04 is ISO week 2026-W01: one week column, the year is the ISO year
    weeks = [c for c in columns if c.kind == "Week"]
    assert [(c.code, c.header, c.pdate) for c in weeks] == [("2026-01", "26-W01", "202601")]
    months = [c for c in columns if c.kind == "Month"]
    assert [(c.code, c.header) for c in months] == [("202601", "26-01"), ("202512", "25-12")]
    assert [c.index for c in columns] == list(range(1, 11))


def test_column_kind_is_inferred_from_the_code():
    assert [FCostColumnMeta(code=c).kind for c in ["", "2026-19", "20260505", "202605", "12345"]] == [
        "Unknown", "Week", "Day", "Month", "Unknown"]


# --- trend lookup (BmesFCostReportCalculationService.cs:792-838) -----------------------------


def test_trend_group_and_period_candidates():
    assert list(dataset._trend_group_candidates(" A::B::C ")) == ["A::B::C", "A::B", "A"]
    assert list(dataset._trend_group_candidates("::x")) == ["::x"]  # separator at 0 stops the walk
    week = FCostColumnMeta(index=3, code="2026-19", pdate="202619")
    # digits come from PDate + Code ("2026192026"): the first six are the year and week
    assert list(dataset._trend_period_candidates(week)) == ["W:202619", "2026-19", "202619"]
    day = FCostColumnMeta(index=1, code="20260505", pdate="20260505")
    assert list(dataset._trend_period_candidates(day)) == ["2026-05-05", "20260505", "20260505"]
    assert list(dataset._trend_period_candidates(FCostColumnMeta(index=1))) == []


def test_lookup_trend_ppm_takes_the_first_period_then_group_candidate():
    report_ = FCostReport(columns=[FCostColumnMeta(index=1, code="2026-19", pdate="202619")])

    def total(**ppm):
        return [SummaryPivotRow("x", {"W:202619": 1.0}, False), SummaryPivotRow("TOTAL", ppm, True)]

    trend = NgRateTrend({"A": total(**{"2026-19": 7.0}), "A::B": total(**{"2026-19": 5.0, "W:202619": 3.0})})
    assert dataset.lookup_trend_ppm(trend, report_, "A::B::C", 0) == 3.0  # W: key beats the Code key; B beats A
    trend = NgRateTrend({"A": total(**{"W:202619": 2.0}), "A::B": total(**{"2026-19": 5.0})})
    assert dataset.lookup_trend_ppm(trend, report_, "A::B", 0) == 2.0  # period candidates are the outer loop
    assert dataset.lookup_trend_ppm(trend, report_, "A::B", 5) == 0  # column out of range
    assert dataset.lookup_trend_ppm(NgRateTrend({}), report_, "A", 0) == 0


# --- view P gateway (BmesGateway.MES072400.cs) ------------------------------------------------


def test_fcost_from_result_picks_the_biggest_grid_and_forward_fills():
    cols = ["COL0001", "ZTYPE", "TSORT", "MATNR_TX", "MODNO_TX", "VERID_TX", "ZVALU"]
    small = (cols, [["1", "INAMT", "1", "X", "M", "V", ""]])
    grid = (cols, [["10", "INAMT", "1", "SPK", "M1", "L1", ""], ["5", "FCOST", "1", "", "", "", ""],
                   ["x", "FRATE", "1", "", "", "", "Z"]])
    periods = (["ZCOLN", "ZPVTT", "ZPVTT_TX", "PDATE"], [["COL0001", "20260505", "05-05", "20260505"],
                                                           ["COL0099", "x", "x", "x"], ["COL0002", None, "h", "p"]])
    response = gateway.fcost_from_result(result_of(small, grid, periods))
    assert [r.ztype for r in response.rows] == ["INAMT", "FCOST", "FRATE"]
    assert [(r.matnrtx, r.modnotx, r.veridtx) for r in response.rows] == [("SPK", "M1", "L1")] * 3
    assert response.rows[1].zvalu == "" and response.rows[2].zvalu == "Z"  # ZVALU is not copied down
    assert [r.get_col(1) for r in response.rows] == [10.0, 5.0, 0.0]  # unparsable number -> 0
    assert [(c.index, c.code, c.header, c.pdate) for c in response.columns] == [
        (1, "20260505", "05-05", "20260505"), (2, "", "h", "p")]  # COL0099 dropped, null string -> ""


def test_fcost_from_result_without_grid_is_empty():
    assert gateway.fcost_from_result(result_of((["A"], [["1"]]))).rows == []


def test_a_non_string_period_code_fails_the_day_like_the_dotnet_parse():
    grid = (["COL0001", "ZTYPE", "TSORT"], [["1", "INAMT", "1"]])
    periods = (["ZCOLN", "ZPVTT", "PDATE"], [["COL0001", 20260505, "20260505"]])
    payload = {"result": "S", "message": "", "resultSets": [
        {"columns": grid[0], "rows": grid[1]}, {"columns": periods[0], "rows": periods[1]}]}
    client = FixtureToolClient({"AI_TOOL_00001": [(None, payload)]})
    logs: list[str] = []
    pulls, result = report.backfill_raw(client, date(2026, 5, 5), date(2026, 5, 5), logs.append)
    assert pulls == {} and result.failed_days == 1
    assert logs[1].startswith("[WARN] F-Cost API error:") and "type 'Number'" in logs[1]
    assert logs[-1] == "RAW backfill done: fetched=0, skipped=0, failed=1"


# --- view V raw breakdown ---------------------------------------------------------------------


def _v_source(**kw):
    base = dict(facility="GN", plant="3200", line="L1", product_code="P1", product_name="SPK-1", material_code="RM1",
                material_name="Magnet", period_key="2026-19", standard_vnd=Decimal(100), actual_vnd=Decimal(200))
    base.update(kw)
    return gateway.RawSourceRow(**base)


def test_raw_breakdown_rows_rounding_filters_and_sums():
    week = raw_breakdown.RawPeriod(0, "2026-19", "26-W19", "Week", date(2026, 5, 4), date(2026, 5, 11))
    shifts = [raw_breakdown.RawLineShift("G", "Mid", "spk-1_l1")]
    source = [
        _v_source(actual_vnd=Decimal("200.5")),  # net 100.5 -> 101 (MidpointRounding.AwayFromZero)
        _v_source(actual_vnd=Decimal("150.25")),  # same key: 50.25 added before rounding: 150.75 -> 151
        _v_source(material_code="RM2", material_name="Cone", actual_vnd=Decimal("100.4")),  # 0.4 -> dropped
        _v_source(material_code="RM3", material_name="Neg", actual_vnd=Decimal(50)),  # negative -> dropped
        _v_source(plant="3100"), _v_source(facility="XX"), _v_source(period_key="2026-18"),
        _v_source(product_name="OTHER"),  # line shift "OTHER_L1" is not registered
        _v_source(material_code="rm1", actual_vnd=Decimal("140")),  # code compares ignoring case: net 40 added
    ]
    rows = raw_breakdown.build_raw_breakdown_rows(source, [week], shifts, "GN", "3200")
    (row,) = rows["2026-19"]
    assert (row.group_name, row.model_name, row.material_code, row.material_name) == ("G", "Mid", "RM1", "Magnet")
    # 100.5 + 50.25 + 40 = 190.75 -> 191
    assert row.fcost_by_period == {"2026-19": Decimal(191)} and row.total_fcost_vnd == 191 and row.source_rows == 3


def test_raw_breakdown_windows_follow_view_v_seven_period_answers():
    class Recorder:
        def __init__(self):
            self.calls = []

        def execute(self, tool_name, parameters, language="EN"):
            self.calls.append(parameters)
            return ToolResult(tool_name, "S", "", [])

    periods = []
    monday = date(2026, 5, 4)
    for n in range(9):  # 9 consecutive ISO weeks W19 down to W11
        start = date.fromordinal(monday.toordinal() - 7 * n)
        year, week, _ = start.isocalendar()
        periods.append(raw_breakdown.RawPeriod(n, f"{year}-{week:02d}", "h", "Week", start,
                                               date.fromordinal(start.toordinal() + 7)))
    periods.append(raw_breakdown.RawPeriod(9, "202605", "h", "Month", date(2026, 5, 1), date(2026, 6, 1)))
    client = Recorder()
    raw_breakdown._fetch_raw_source_rows(client, periods)
    # W19's call covers back to 2026-03-23 (W13); W12 starts a second window (BmesFcostActualService.cs:439-453)
    assert [(c["SDATE"], c["ZGUBN"]) for c in client.calls] == [
        ("2026-05-10", "W"), ("2026-03-22", "W"), ("2026-05-31", "M")]


def test_raw_periods_and_line_shifts():
    columns = report.build_period_columns(date(2026, 4, 13), date(2026, 5, 6))
    rep = FCostReport(columns=columns)
    periods = raw_breakdown.build_raw_periods(rep, raw_breakdown.latest_period_indexes(rep))
    assert [(p.key, p.kind, p.start_date.isoformat(), p.end_date_exclusive.isoformat()) for p in periods] == [
        ("2026-19", "Week", "2026-05-04", "2026-05-11"), ("2026-18", "Week", "2026-04-27", "2026-05-04"),
        ("2026-17", "Week", "2026-04-20", "2026-04-27"), ("2026-16", "Week", "2026-04-13", "2026-04-20"),
        ("202605", "Month", "2026-05-01", "2026-06-01"), ("202604", "Month", "2026-04-01", "2026-05-01")]
    assert [p.ordinal for p in periods] == list(range(6))
    groups = [
        ModelGroupRecord(name=" ", mid_groups=[MidGroupRecord(material="", sub_groups=[
            SubGroupRecord(line_shifts=[" A_1 ", "a_1", ""])])]),
        ModelGroupRecord(name="G", mid_groups=[MidGroupRecord(material="M", sub_groups=[
            SubGroupRecord(line_shifts=["B_2"], sub_groups=[SubGroupRecord(line_shifts=["C_3"])])])]),
    ]
    assert [(s.group_name, s.model_name, s.line_shift) for s in raw_breakdown.build_raw_line_shifts(groups)] == [
        ("-", "", "A_1"), ("G", "M", "B_2"), ("G", "M", "C_3")]


# --- core parts (view G) ----------------------------------------------------------------------


def g_result(rows, periods=None):
    cols = ["CPTYP_TX", "COL0001", "ZTYPE", "FACCO_TX", "FACCO", "CPTYP", "ZTOTE", "COL0002"]
    pcols = ["ZCOLN", "ZPVTT", "ZPVTT_TX", "PDATE"]
    return result_of((cols, rows), (pcols, periods if periods is not None else [
        ["COL0001", "2026-19", "26-W19", "202619"], ["COL0002", "202605", "26-05", "202605"]]))


def test_core_parts_parse_numbers_fill_and_column_kinds():
    parsed = gateway.core_parts_from_result(g_result([
        ["Total", "1,234.5", "INAMT", "GN", "GN", "", "1", True],
        ["", "abc", "FCOST", "", "", "", "", None],
        ["x", 5, "OTHER", "", "", "", "", 7],
    ], periods=[["COL0001", "2026-19", "26-W19", "202619"], ["col0001", "x", "y", "z"], ["COL0002", "", "", ""],
                ["COL0003", " ", "", "20260101"], ["COL0004", "", "", "202605"]]))
    assert [r.get_col(1) for r in parsed.rows] == [1234.5, None, 5.0]
    assert [r.get_col(2) for r in parsed.rows] == [None, None, 7.0]  # true is not a number
    assert (parsed.rows[1].cptyptx, parsed.rows[1].faccotx, parsed.rows[1].facco) == ("Total", "GN", "GN")
    assert parsed.rows[2].cptyptx == "x"  # a non-triplet row ends the fill
    assert parsed.column_count == 4
    # the first entry per index is kept; an entry with no code, header and pdate is skipped; Kind from code or pdate
    assert [(c.col_index, c.kind) for c in parsed.columns] == [(1, "Week"), (3, "Day"), (4, "Month")]


def test_core_parts_snapshot_picks_the_total_triplet():
    def parsed(rows):
        return gateway.core_parts_from_result(g_result(rows))

    marked = parsed([
        ["Magnet", "1", "INAMT", "GN", "GN", "MG", "", 0], ["", "2", "FCOST", "", "", "", "", 0],
        ["Total", "10", "INAMT", "GN", "GN", "", "1", 0], ["", "20", "FCOST", "", "", "", "", 4],
        ["", "0.5", "FRATE", "", "", "", "", 0.6],
    ])
    snapshot = core_parts.build_kpi_snapshot(date(2026, 5, 6), marked)
    assert [(p.col_index, p.total_cost_usd, p.total_rate_percent) for p in snapshot.periods] == [
        (1, 20.0, 0.5), (2, 4.0, 0.6)]

    # no marker and a single INAMT anchor: that anchor is the total
    single = core_parts.build_kpi_snapshot(date(2026, 5, 6), parsed([
        ["Magnet", "1", "INAMT", "GN", "GN", "MG", "", 0], ["", "2", "FCOST", "", "", "", "", 0]]))
    assert [p.total_cost_usd for p in single.periods] == [2.0, 0.0]
    # no marker and two anchors: no total -> no values
    none = core_parts.build_kpi_snapshot(date(2026, 5, 6), parsed([
        ["A", "1", "INAMT", "GN", "GN", "A", "", 0], ["B", "2", "INAMT", "GN", "GN", "B", "N", 0]]))
    assert [(p.total_cost_usd, p.total_rate_percent) for p in none.periods] == [(None, None)] * 2
    # the Korean "합계" and a ZTOTE flag of "Y" outrank a plain "0" row (priority 2 / 1 / 0)
    korean = core_parts.build_kpi_snapshot(date(2026, 5, 6), parsed([
        ["A", "1", "INAMT", "GN", "GN", "A", "Y", 0], ["", "3", "FCOST", "", "", "", "", 0],
        ["합계", "1", "INAMT", "GN", "GN", "", "0", 0], ["", "9", "FCOST", "", "", "", "", 0]]))
    assert [p.total_cost_usd for p in korean.periods] == [9.0, 0.0]


def test_core_parts_query_dates_and_range_snapshot_keeps_the_latest_value_of_a_period():
    assert core_parts.build_query_dates(date(2026, 4, 13), date(2026, 5, 6), 21) == [
        date(2026, 4, 13), date(2026, 4, 15), date(2026, 5, 6)]
    assert core_parts.build_query_dates(date(2026, 5, 6), date(2026, 5, 6), 21) == [date(2026, 5, 6)]

    def pull(value):
        rows = [["Total", "10", "INAMT", "GN", "GN", "", "1", 0], ["", str(value), "FCOST", "", "", "", "", 0]]
        return gateway.core_parts_from_result(g_result(rows))

    early, late = pull(11), pull(22)
    pulls = {"2026-04-13": early, "2026-05-06": late, "2026-05-07": pull(99)}  # the last one is out of range
    snapshot = core_parts._range_snapshot(pulls, date(2026, 4, 13), date(2026, 5, 6))
    assert snapshot.query_date == date(2026, 5, 6)
    assert [(p.kind, p.pdate, p.total_cost_usd) for p in snapshot.periods] == [("Month", "202605", 0.0),
                                                                              ("Week", "202619", 22.0)]
    assert core_parts._range_snapshot({"2026-04-13": gateway.core_parts_from_result(g_result([]))},
                                      date(2026, 4, 13), date(2026, 5, 6)) is None  # no rows: not a stored date


# --- helpers ---------------------------------------------------------------------------------


def test_dotnet_number_and_digit_rules():
    assert digits_of("20２6-19a") == "20２619"  # char.IsDigit keeps other Unicode decimal digits, drops the rest
    assert [parse_double(v) for v in ["1e3", " 2.5 ", "1,000", "inf", "1_0", "Infinity", True, None, 3]] == [
        1000.0, 2.5, None, None, None, float("inf"), None, None, 3.0]
    assert parse_double_thousands("1,234.50") == 1234.5 and parse_double_thousands("12,34") is None


def test_duplicate_period_keys_fail_like_todictionary():
    cols = [FCostColumnMeta(index=1, code="2026-19", pdate="202619"), FCostColumnMeta(index=2, code="2026-19", pdate="202619")]
    with pytest.raises(ValueError, match="same key"):
        dataset.project_dataset(FCostReport(columns=cols), None, [], None, {})
