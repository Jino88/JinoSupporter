"""Fetch side of the chain (AI_TOOL_00055 view S calls, windows, column map, dedupe) and the progress log."""
from datetime import date

import pytest

from ngrate_helpers import (
    load_case,
    mask,
    payload,
    request_from_case,
    client_from_case,
    run_case,
    run_request,
    simple_request,
    single_window_client,
    tool_row,
)
from pgl.bmes_report.contracts import STAGE_CAUSE, STAGE_DAILY, STAGE_NAMES, STAGE_WEEKLY
from pgl.bmes_report.ngrate_chain import build
from pgl.bmes_report.ngrate_chain.fetch import (
    NG_RECORD_COLUMN_MAP,
    ng_record_parameters,
    ng_record_rows,
    remove_duplicates,
    split_period,
)
from pgl.tool_client import MAX_PERIOD_MONTHS, FixtureToolClient, parse_execute_response


# ── Tool calls and windows ──────────────────────────────────────────────────────────────────────

def test_parameters_are_the_view_s_set_without_inpyn():
    assert ng_record_parameters("3200", date(2026, 3, 1), date(2026, 3, 31)) == {
        "ZTYPE": "S", "WERKS": "3200", "FRDAT": "2026-03-01", "STDAT": "2026-03-31"}


def test_max_period_is_three_months():
    assert MAX_PERIOD_MONTHS == 3


def test_split_period_windows():
    # BmesToolRows.SplitPeriod doc: 2026-07-28 → 2026-10-27 is one 3-month window; one day more is a second one
    assert split_period(date(2026, 7, 28), date(2026, 10, 27)) == [(date(2026, 7, 28), date(2026, 10, 27))]
    assert split_period(date(2026, 7, 28), date(2026, 10, 28)) == [
        (date(2026, 7, 28), date(2026, 10, 27)), (date(2026, 10, 28), date(2026, 10, 28))]
    assert split_period(date(2026, 4, 1), date(2026, 4, 1)) == [(date(2026, 4, 1), date(2026, 4, 1))]
    # DateTime.AddMonths clamps to the month end: Jan 31 + 3 months = Apr 30, so the window ends Apr 29
    assert split_period(date(2026, 1, 31), date(2026, 12, 31)) == [
        (date(2026, 1, 31), date(2026, 4, 29)), (date(2026, 4, 30), date(2026, 7, 29)),
        (date(2026, 7, 30), date(2026, 10, 29)), (date(2026, 10, 30), date(2026, 12, 31))]


def test_a_request_over_three_months_calls_the_tool_per_plant_and_window():
    case = load_case("window_split")
    run = run_case("window_split")
    windows = case["expectedWindows"]  # written by hand in make_fixtures.py, independent of split_period
    assert windows == [["2025-11-20", "2026-02-19"], ["2026-02-20", "2026-03-05"]]
    assert run.client.calls == [
        ("AI_TOOL_00055", {"ZTYPE": "S", "WERKS": plant, "FRDAT": start, "STDAT": end})
        for plant in ("3200", "3220") for start, end in windows
    ]


# ── Column map / result sets ────────────────────────────────────────────────────────────────────

def test_rows_use_internal_column_names_and_drop_verid():
    result = parse_execute_response("AI_TOOL_00055", payload([tool_row("2026-04-01", 7, 9000, shift="N")]))
    (row,) = ng_record_rows(result)
    assert row["product_date"] == "2026-04-01" and row["materialname"] == "MAT-A"
    assert row["production_line"] == "L01" and row["shift"] == "N"
    assert (row["qtyinput"], row["qtyng"]) == ("9000", "7")
    assert row["processcode"] == "100" and row["processname"] == "Proc1" and row["ngname"] == "NG1"
    assert "verid" not in row
    assert {name.lower() for name in NG_RECORD_COLUMN_MAP.values()} <= set(row)


def test_find_set_takes_the_largest_set_that_has_all_three_columns_and_cells_become_text():
    columns = ["AUFNR", "WDATE", "NGQTY_O", "MAKTX", "USEYN", "ZCODE_TX"]
    small = {"columns": columns, "rows": [["W1", "2026-04-01", 1, "A", "Y", None]]}
    big = {"columns": [c.lower() for c in columns], "rows": [
        ["W2", "2026-04-01", 2, "B", True, "x"], ["W3", "2026-04-02", 3.5, "B", "Y", "y"]]}
    without_ng = {"columns": ["AUFNR", "WDATE"], "rows": [["W4", "2026-04-01"]] * 5}
    result = parse_execute_response("T", {"result": "S", "resultSets": [small, without_ng, big]})
    rows = ng_record_rows(result)
    assert [r["workorder"] for r in rows] == ["W2", "W3"]
    assert rows[0]["use"] == "True" and rows[1]["qtyng"] == "3.5"
    only_small = parse_execute_response("T", {"result": "S", "resultSets": [small, without_ng]})
    assert ng_record_rows(only_small)[0]["ngname"] == ""  # null → ""
    assert ng_record_rows(parse_execute_response("T", {"result": "S", "resultSets": [without_ng]})) == []


# ── De-duplication (NgRateService.RemoveDuplicates / ResolveRow, :671-746) ──────────────────────

def dup_row(order, inqty, ngqty, **extra):
    row = {"production_line": "L01", "processcode": "100", "processname": "Proc1", "ngname": "NG1",
           "materialname": "MAT-A", "product_date": "2026-04-01", "shift": "D", "workorder": order,
           "qtyinput": str(inqty), "qtyng": str(ngqty)}
    row.update(extra)
    return row


def test_duplicates_follow_the_five_resolution_rules():
    # 1. identical values → keep B (the later row)
    assert [r["workorder"] for r in remove_duplicates([dup_row("A", 5000, 12), dup_row("B", 5000, 12)])] == ["B"]
    # 2. different input → the larger input, whichever position
    assert [r["workorder"] for r in remove_duplicates([dup_row("A", 8000, 9), dup_row("B", 5000, 9)])] == ["A"]
    assert [r["workorder"] for r in remove_duplicates([dup_row("A", 5000, 9), dup_row("B", 8000, 9)])] == ["B"]
    # 3. same input, one NG is 0 → the non-zero one
    assert [r["qtyng"] for r in remove_duplicates([dup_row("A", 6000, 7), dup_row("B", 6000, 0)])] == ["7"]
    assert [r["qtyng"] for r in remove_duplicates([dup_row("A", 6000, 0), dup_row("B", 6000, 7)])] == ["7"]
    # 4. same input, both NG 0 → B
    assert [r["workorder"] for r in remove_duplicates([dup_row("A", 6000, 0), dup_row("B", 6000, 0)])] == ["B"]
    # 5. same input, both non-zero → NG summed; three rows merge from the last one backwards: (5 + 6) + 4
    merged = remove_duplicates([dup_row("A", 6000, 4), dup_row("B", 6000, 5), dup_row("C", 6000, 6)])
    assert [(r["workorder"], r["qtyng"]) for r in merged] == [("C", "15")]


def test_dedupe_key_ignores_blanks_and_normalised_text_but_not_other_fields():
    rows = [
        dup_row("A", 100, 1, ngname=" NG  1 "), dup_row("B", 100, 1, ngname="NG 1"),  # same key after Normalize + trim
        dup_row("C", 100, 1, shift="N"),      # other shift
        dup_row("D", 100, 1, product_date="2026-04-02"),
    ]
    assert [r["workorder"] for r in remove_duplicates(rows)] == ["B", "C", "D"]


# ── Data set: LineShift pre-filter, Routing / Reason tables ─────────────────────────────────────

def test_rows_of_other_line_shifts_are_dropped_and_tables_come_from_settings():
    rows = [tool_row("2026-04-01", 5, 9000), tool_row("2026-04-01", 5, 9000, material="OTHER", order="X")]
    request = simple_request("2026-04-01", "2026-04-01")
    request.settings["reasonRows"] = [{"processName": "Proc1", "ngName": "NG  1", "reason": "AWF"}]
    run = run_request(request, single_window_client("2026-04-01", "2026-04-01", rows))
    lines = run.lines(STAGE_DAILY)
    assert "LineShift pre-filter: 1 selected." in lines
    assert "  Recent rows after LineShift filter: 1" in lines
    assert "Reason table from settings DB (1 rows)." in lines
    assert [mask(m) for m in lines if m.startswith("NG data ready")] == [
        "NG data ready in memory: <handle> (1 rows, routing 1, reason 1, N ms)"]


# ── Progress log ────────────────────────────────────────────────────────────────────────────────

def test_fetch_log_text_matches_ngrate_service():
    rows = [tool_row(f"2026-0{3 if d > 29 else 4}-{d:02d}", 5, 9000, order=f"W{d}") for d in (30, 31)]
    rows += [tool_row(f"2026-04-0{d}", 5, 9000, order=f"W{d}") for d in (1, 2)]
    run = run_request(simple_request("2026-03-30", "2026-04-02"), single_window_client("2026-03-30", "2026-04-02", rows))
    lines = [mask(m) for m in run.lines(STAGE_DAILY)]
    assert lines[:20] == [
        "Fetching data: 2026-03-30 ~ 2026-04-02",
        "[start] Initializing…",
        "[start] Using local Routing/Reason tables.",
        "Date range: 03/30 – 04/02  (server: 4 day(s) / cache: 0 day(s))",
        "LineShift pre-filter: 1 selected.",
        "─── Server fetch  03/30 – 04/02 (4 day(s))",
        "Source: PLATFORM_API AI_TOOL_00055 view S (MES020210), plants 3200 / 3220.",
        "Fetching 03/30 – 04/02… (1/1)",
        "  WERKS 3200: 4 rows",
        "  WERKS 3220: 0 rows",
        "  API 2026-03-30 ~ 2026-04-02: 3200 4 rows, 3220 0 rows",
        "Collected 4 rows. Removing duplicates…",
        "4 rows after deduplication.",
        "  Recent rows after LineShift filter: 4",
        "Routing table from settings DB (1 rows).",
        "[WARN] No Reason data (settings DB empty, file not found).",
        "NG data ready in memory: <handle> (4 rows, routing 1, reason 0, N ms)",
        "Done. Data: <handle>  (total N ms since start)",
        "Using NG data: <handle>",
        "─── Building Group/Mid/Sub hierarchy reports",
    ]
    assert lines[20] == "Starting hierarchy summary and Mid detail reports in parallel."
    assert lines[-1] == "[Mid detail] Report complete (N ms total)."


def test_single_day_request_uses_the_single_date_label():
    run = run_request(simple_request("2026-04-01", "2026-04-01"),
                      single_window_client("2026-04-01", "2026-04-01", [tool_row("2026-04-01", 5, 9000)]))
    lines = run.lines(STAGE_DAILY)
    assert "Date range: 04/01 – 04/01  (server: 1 day(s) / cache: 0 day(s))" in lines
    assert "Fetching 04/01… (1/1)" in lines


def test_stage_names_and_report_log_prefixes():
    run = run_case("boundary_week_month")
    assert {stage for stage, _ in run.logs} == {STAGE_DAILY, STAGE_WEEKLY} <= set(STAGE_NAMES)
    assert STAGE_CAUSE not in {stage for stage, _ in run.logs}  # the .NET cause stage logs nothing
    assert run.logs[0] == (STAGE_DAILY, "Fetching data: 2026-03-25 ~ 2026-04-08")
    daily = run.lines(STAGE_DAILY)
    assert any(m.startswith("[Hierarchy summary] ") for m in daily) and any(m.startswith("[Mid detail] ") for m in daily)
    assert run.lines(STAGE_WEEKLY)[0].startswith("Reusing Daily hierarchy report: ngrate-data/")
    # the daily stage comes first, the weekly stage last
    assert [s for s, _ in run.logs] == sorted((s for s, _ in run.logs), key=lambda s: s == STAGE_WEEKLY)


def test_a_plant_error_is_a_warning_and_the_other_plant_still_counts():
    run = run_case("plant_error")
    lines = run.lines(STAGE_DAILY)
    assert "[WARN] WERKS 3220 API error: AI_TOOL_00055: SERVER_DOWN" in lines
    api = next(m for m in lines if m.startswith("  API "))
    assert api.endswith(", 3220 failed") and api.startswith("  API 2026-03-25 ~ 2026-04-08: 3200 ")
    daily = run.result.daily_tab
    assert not any("TIU-C11-20" in section["id"] and section["reasonRows"] for section in daily["modelSections"])


def test_no_rows_at_all_is_an_error():
    request = simple_request("2026-04-01", "2026-04-02")
    run = single_window_client("2026-04-01", "2026-04-02", [])
    logs = []
    with pytest.raises(RuntimeError, match="Daily data fetch or save failed."):
        build(request, run, lambda stage, message: logs.append(message))
    assert logs[-1] == "[ERROR] No data available for the selected date range."


def test_both_plants_failing_is_the_same_error():
    request = simple_request("2026-04-01", "2026-04-02")
    bad = {"toolName": "AI_TOOL_00055", "result": "B", "message": "bad parameter", "resultSets": []}
    client = FixtureToolClient({"AI_TOOL_00055": [(None, bad)]})
    logs = []
    with pytest.raises(RuntimeError, match="Daily data fetch or save failed."):
        build(request, client, lambda stage, message: logs.append(message))
    assert "[WARN] WERKS 3200 API error: AI_TOOL_00055: bad parameter" in logs
    assert "  API 2026-04-01 ~ 2026-04-02: 3200 failed, 3220 failed" in logs


def test_request_validation_messages():
    case = load_case("boundary_week_month")
    client = client_from_case(case)

    request = request_from_case(case)
    request.end_date = date(2026, 3, 1)
    with pytest.raises(ValueError, match="End date must be on or after start date."):
        build(request, client, lambda *_: None)

    request = request_from_case(case)
    request.groups = []
    with pytest.raises(ValueError, match="At least one model group must be selected."):
        build(request, client, lambda *_: None)

    request = request_from_case(case)
    for group in request.groups:
        for mid in group.mid_groups:
            mid.sub_groups = []
    with pytest.raises(ValueError, match="The selected groups do not contain a LineShift."):
        build(request, client, lambda *_: None)
    assert client.calls == []  # nothing was fetched for an invalid request


def test_trend_by_mid_carries_the_group_summary_for_fcost():
    request = simple_request("2026-03-30", "2026-04-02")
    rows = [tool_row("2026-03-30", 10, 10000), tool_row("2026-04-01", 30, 10000)]
    run = run_request(request, single_window_client("2026-03-30", "2026-04-02", rows))
    trend = run.result.trend_by_mid
    # allGroupNames of HierReportBuilder: group, "Group::Material", sub-group key ("<default>" for the nameless one), LineShift
    assert list(trend.group_summary) == ["GRP", "GRP::MAT-A", "GRP::MAT-A::<default>", "MAT-A_L01"]
    summary = trend.group_summary["GRP::MAT-A"]
    assert [(r.process_type, r.is_total) for r in summary] == [("TOTAL", True), ("MAIN", False)]
    expected = {"2026-04-01": 3000, "2026-03-30": 1000, "W:202614": 2000, "M:202604": 3000, "M:202603": 1000}
    assert summary[0].ppm == expected and summary[1].ppm == expected  # (10 + 30) / 20,000 = 2,000 for the week
    assert trend.report is not None
