"""Hand-calculated expectations at week / month / year boundaries (Daily, 원인 비중, Weekly).

Every expected number is worked out from the C# code named in the comments, not read from the
Python output. NG Rate formulas used throughout:
  PPM of a (process type, process, NG name, period) cell = round(Σng / Σinput × 1,000,000), half to even
  (NgRateReportService.CalcPpm, NgRateReportService.cs:1161-1165) — weeks and months sum the raw
  quantities of their days first, they do not average the daily PPMs (BuildComboPpm, :865-877).
  Week key = Calendar.GetWeekOfYear(FirstDay, Monday) with the calendar year (GetWeekKey, :1192-1198).
"""
import pytest

from ngrate_helpers import run_request, simple_request, single_window_client, tool_row
from pgl.bmes_report.ngrate_chain.periods import (
    expand_period_for_week_and_month,
    get_month_key,
    get_week_key,
)
from datetime import date


def keys(periods, kind):
    return [p["key"] for p in periods if p["kind"] == kind]


# ── Daily: a week (03-30 Mon .. 04-05 Sun) that crosses March / April ────────────────────────────

DAILY_ROWS = [
    tool_row("2026-03-26", 30, 10000, order="A"),   # W:202613, M:202603
    tool_row("2026-03-30", 10, 10000, order="B"),   # W:202614, M:202603   1000 ppm
    tool_row("2026-03-31", 10, 20000, order="C"),   # W:202614, M:202603    500 ppm
    tool_row("2026-04-01", 30, 10000, order="D"),   # W:202614, M:202604   3000 ppm
    tool_row("2026-04-02", 20, 40000, order="E"),   # W:202614, M:202604    500 ppm
]


@pytest.fixture(scope="module")
def daily_run():
    request = simple_request("2026-03-26", "2026-04-02", form_settings={
        "weekly:model:GRP::MAT-A": {"displayMode": "Group", "target": 1000.0}})
    return run_request(request, single_window_client("2026-03-26", "2026-04-02", DAILY_ROWS))


def test_week_and_month_keys_of_the_boundary_days():
    assert [get_week_key(d) for d in ("2026-03-29", "2026-03-30", "2026-04-05", "2026-04-06")] == [
        "W:202613", "W:202614", "W:202614", "W:202615"]
    assert [get_month_key(d) for d in ("2026-03-31", "2026-04-01")] == ["M:202603", "M:202604"]


def test_daily_period_columns_cover_dates_weeks_and_months_newest_first(daily_run):
    periods = daily_run.result.daily_tab["periods"]
    assert keys(periods, "date") == ["2026-04-02", "2026-04-01", "2026-03-31", "2026-03-30", "2026-03-26"]
    assert keys(periods, "week") == ["W:202614", "W:202613"]
    assert keys(periods, "month") == ["M:202604", "M:202603"]
    by_key = {p["key"]: p for p in periods}
    assert by_key["W:202614"]["header"] == "W14" and by_key["M:202604"]["header"] == "M4"
    assert by_key["2026-03-31"]["header"] == "03/31"
    # BmesReportProjection.PeriodBounds: ISO Monday of the week number / first of the month.
    assert (by_key["W:202614"]["startDate"], by_key["W:202614"]["endDateExclusive"]) == ("2026-03-30", "2026-04-06")
    assert (by_key["M:202603"]["startDate"], by_key["M:202603"]["endDateExclusive"]) == ("2026-03-01", "2026-04-01")
    assert [p["sortOrder"] for p in periods] == list(range(len(periods)))
    assert daily_run.result.daily_tab["referenceDatePeriodKey"] == "2026-04-02"


def test_daily_group_ppm_sums_quantities_across_the_week_and_month_boundary(daily_run):
    group = daily_run.result.daily_tab["summaryRows"][0]
    assert group["rowId"] == "G::GRP" and group["level"] == "group"
    assert group["ppmByPeriod"] == {
        "2026-04-02": 500, "2026-04-01": 3000, "2026-03-31": 500, "2026-03-30": 1000, "2026-03-26": 3000,
        # week 14 = 03-30..04-02: Σng 70 / Σinput 80,000 = 875 (the mean of the day PPMs would be 1,250)
        "W:202614": 875,
        "W:202613": 3000,
        # March = 03-26 + 03-30 + 03-31: 50 / 40,000 = 1,250; April = 04-01 + 04-02: 50 / 50,000 = 1,000
        "M:202604": 1000,
        "M:202603": 1250,
    }


def test_daily_model_process_type_and_reason_rows(daily_run):
    rows = daily_run.result.daily_tab["summaryRows"]
    assert [(r["rowId"], r["parentRowId"], r["depth"], r["level"], r["display"]) for r in rows] == [
        ("G::GRP", None, 0, "group", "GRP"),
        ("M::GRP::MAT-A", "G::GRP", 1, "model", "MAT-A"),
        ("PT::GRP::MAT-A::0", "M::GRP::MAT-A", 2, "process-type", "MAIN"),
    ]
    assert rows[1]["ppmByPeriod"] == rows[0]["ppmByPeriod"] == rows[2]["ppmByPeriod"]
    assert rows[0]["inputByPeriod"] == {} and rows[0]["ngByPeriod"] == {}

    section = daily_run.result.daily_tab["modelSections"][0]
    assert (section["id"], section["lineShiftCount"]) == ("GRP::MAT-A", 1)
    total, detail = section["reasonRows"]  # no reason table → every NG is "Other"
    assert (total["rowId"], total["reason"], total["isTotal"], total["processName"], total["parentRowId"]) == (
        "R::GRP::MAT-A::0", "Other", True, "Total", None)
    assert (detail["rowId"], detail["parentRowId"], detail["rank"], detail["processType"], detail["processName"],
            detail["ngName"]) == ("R::GRP::MAT-A::0::1", "R::GRP::MAT-A::0", 1, "MAIN", "Proc1", "NG1")
    assert total["ppmByPeriod"] == detail["ppmByPeriod"] == rows[1]["ppmByPeriod"]


def test_weekly_tab_across_the_boundary(daily_run):
    weekly = daily_run.result.weekly_tab
    # Weekly keeps dates, weeks and months of the Daily periods
    assert [p["key"] for p in weekly["periods"]] == [p["key"] for p in daily_run.result.daily_tab["periods"]]
    # BmesWeeklyReportCalculationService.cs:88-90: the second-newest week is the sort reference
    assert weekly["sortReferencePeriodKey"] == "W:202613"

    (target,) = weekly["targetRows"]  # no named sub-group → one "group" row with the form setting's target
    assert (target["rowId"], target["rowKind"], target["targetPpm"]) == ("M::GRP::MAT-A", "group", 1000)
    assert target["baselinePpm"] is None  # the .NET code looks "202512" up without the "M:" prefix (always 0)
    assert target["ppmByPeriod"] == {"W:202614": 875, "W:202613": 3000, "M:202604": 1000, "M:202603": 1250}
    # achievement = target / newest week with PPM > 0 (LatestPpm, :348-357) × 100
    assert target["achievementPercent"] == pytest.approx(1000 / 875 * 100)

    (defect,) = weekly["topDefects"]
    assert (defect["rank"], defect["lineShift"], defect["processType"], defect["processName"], defect["ngName"]) == (
        1, "GRP::MAT-A", "MAIN", "Proc1", "NG1")
    assert defect["ppmByPeriod"] == {
        "2026-04-02": 500, "2026-04-01": 3000, "2026-03-31": 500, "2026-03-30": 1000, "2026-03-26": 3000,
        "W:202614": 875, "W:202613": 3000, "M:202604": 1000, "M:202603": 1250,
    }
    assert [(t["id"], t["label"]) for t in weekly["trendSeries"]] == [("G::GRP", "GRP"), ("M::GRP::MAT-A", "MAT-A")]


def test_weekly_details_read_the_whole_week_and_month_around_the_request():
    """Request 04-01..04-02 (Wed-Thu): the week started on 03-30 and the month on 04-01, so the Weekly detail rows
    load from min(week start, month start) = 03-30 (ExpandPeriodForWeekAndMonth, NgRateReportService.cs:879-896)."""
    rows = [
        tool_row("2026-03-30", 10, 10000, order="B"),
        tool_row("2026-03-31", 10, 20000, order="C"),
        tool_row("2026-04-01", 30, 10000, order="D"),
        tool_row("2026-04-02", 20, 40000, order="E"),
    ]
    request = simple_request("2026-04-01", "2026-04-02")
    run = run_request(request, single_window_client("2026-04-01", "2026-04-02", rows))
    (defect,) = run.result.weekly_tab["topDefects"]
    assert run.result.weekly_tab["sortReferencePeriodKey"] == "W:202614"  # one week column → index 0
    assert defect["ppmByPeriod"]["W:202614"] == 875      # all four days; April alone would be 1,000
    assert defect["ppmByPeriod"]["M:202603"] == 667      # 20 / 30,000 (03-30 and 03-31)
    assert defect["ppmByPeriod"]["M:202604"] == 1000
    assert expand_period_for_week_and_month(date(2026, 4, 1), date(2026, 4, 2)) == (date(2026, 3, 30), date(2026, 5, 1))


# ── Year boundary: W:202553 / W:202601 ───────────────────────────────────────────────────────────

YEAR_ROWS = [
    tool_row("2025-12-30", 10, 10000, order="A"),   # 2025-01-01 is a Wednesday → Dec 29-31 are W:202553
    tool_row("2025-12-31", 30, 10000, order="B"),
    tool_row("2026-01-01", 50, 10000, order="C"),   # 2026-01-01 is a Thursday → week 1 holds Jan 1-4
    tool_row("2026-01-02", 30, 20000, order="D"),
]


@pytest.fixture(scope="module")
def year_run():
    request = simple_request("2025-12-30", "2026-01-02")
    return run_request(request, single_window_client("2025-12-30", "2026-01-02", YEAR_ROWS))


def test_year_boundary_splits_the_calendar_week_in_two_columns(year_run):
    assert [get_week_key(d) for d in ("2025-12-28", "2025-12-29", "2025-12-31", "2026-01-01", "2026-01-04", "2026-01-05")] == [
        "W:202552", "W:202553", "W:202553", "W:202601", "W:202601", "W:202602"]
    daily = year_run.result.daily_tab
    assert keys(daily["periods"], "week") == ["W:202601", "W:202553"]
    assert keys(daily["periods"], "month") == ["M:202601", "M:202512"]
    group = daily["summaryRows"][0]["ppmByPeriod"]
    assert group["W:202553"] == 2000   # (10 + 30) / 20,000
    assert group["W:202601"] == 2667   # (50 + 30) / 30,000 = 2,666.67 → 2,667
    assert group["M:202512"] == 2000 and group["M:202601"] == 2667


def test_year_boundary_period_bounds_follow_the_iso_calendar_like_dotnet(year_run):
    by_key = {p["key"]: p for p in year_run.result.daily_tab["periods"]}
    # ISOWeek.ToDateTime(2026, 1, Monday) = 2025-12-29 (BmesReportProjection.cs:133-140)
    assert (by_key["W:202601"]["startDate"], by_key["W:202601"]["endDateExclusive"]) == ("2025-12-29", "2026-01-05")
    # 2025 has 52 ISO weeks, so week 53 fails `week <= ISOWeek.GetWeeksInYear(year)` and gets no bounds
    assert (by_key["W:202553"]["startDate"], by_key["W:202553"]["endDateExclusive"]) == (None, None)
    assert (by_key["M:202512"]["startDate"], by_key["M:202512"]["endDateExclusive"]) == ("2025-12-01", "2026-01-01")


def test_year_boundary_weekly_sort_column_and_top_defect(year_run):
    weekly = year_run.result.weekly_tab
    assert weekly["sortReferencePeriodKey"] == "W:202553"  # second-newest of [W:202601, W:202553]
    (defect,) = weekly["topDefects"]
    assert defect["ppmByPeriod"]["W:202553"] == 2000 and defect["ppmByPeriod"]["W:202601"] == 2667
    assert expand_period_for_week_and_month(date(2025, 12, 30), date(2026, 1, 2)) == (date(2025, 12, 1), date(2026, 2, 1))


# ── 원인 비중: monthly PPM across March / April ──────────────────────────────────────────────────

CAUSE_ROWS = [
    tool_row("2026-03-30", 10, 10000, material="BRS-161016S08ZZ", process="Hearing Test", ng="Noise Defect", order="A"),
    tool_row("2026-03-31", 20, 10000, material="BRS-161016S08ZZ", process="Hearing Test", ng="Noise Defect", order="B"),
    tool_row("2026-04-01", 40, 10000, material="BRS-161016S08ZZ", process="Hearing Test", ng="Noise Defect", order="C"),
    tool_row("2026-04-02", 50, 30000, material="BRS-161016S08ZZ", process="Hearing Test", ng="Noise Defect", order="D"),
]


@pytest.fixture(scope="module")
def cause_run():
    request = simple_request(
        "2026-03-30", "2026-04-02", material="BRS-161016S08ZZ", process="Hearing Test", process_type="FUNCTION")
    return run_request(request, single_window_client("2026-03-30", "2026-04-02", CAUSE_ROWS))


def test_cause_tab_has_only_month_periods_keeping_their_overall_sort_order(cause_run):
    cause = cause_run.result.cause_monthly_tab
    # FromNgRate numbers dates (4) then weeks (1) then months, the cause tab keeps the month entries
    assert [(p["key"], p["kind"], p["sortOrder"]) for p in cause["periods"]] == [
        ("M:202604", "month", 5), ("M:202603", "month", 6)]


def test_cause_detail_and_subtotal_rows_per_month(cause_run):
    rows = cause_run.result.cause_monthly_tab["rows"]
    assert len(rows) == 136  # the catalog of BmesCauseMonthlyCalculationService, row for row
    subtotal, noise, touch, thd = rows[:4]
    assert (subtotal["rowId"], subtotal["isSubtotal"], subtotal["model"]) == ("cause::000", True, "BRS-161016S08ZZ")
    assert (noise["rowId"], noise["type"], noise["process"], noise["ngName"], noise["number"], noise["cause"],
            noise["shareRatio"]) == ("cause::001", "FUNCTION", "Hearing Test", "Noise Defect", 1, "AWF", 0.4)
    # March: (10 + 20) / 20,000 = 1,500; April: (40 + 50) / 40,000 = 2,250 (one matching cell each)
    assert noise["ppmByPeriod"] == {"M:202604": 2250, "M:202603": 1500}
    assert touch["ppmByPeriod"] == {"M:202604": 0, "M:202603": 0}  # no data for "Touch Defect"
    # the subtotal sums the detail rows below it up to the next subtotal
    assert subtotal["ppmByPeriod"] == {"M:202604": 2250, "M:202603": 1500}
    assert subtotal["weightedPpmByPeriod"] == {"M:202604": 0, "M:202603": 0} and subtotal["shareRatio"] is None
    # weighted = subtotal × share, even for a row without data of its own (:29-35)
    assert noise["weightedPpmByPeriod"] == {"M:202604": pytest.approx(900), "M:202603": pytest.approx(600)}
    assert touch["shareRatio"] == 0.2
    assert touch["weightedPpmByPeriod"] == {"M:202604": pytest.approx(450), "M:202603": pytest.approx(300)}
    assert thd["weightedPpmByPeriod"] == {"M:202604": pytest.approx(900), "M:202603": pytest.approx(600)}
    # other models of the catalog have no matching group
    other = next(r for r in rows if r["model"] == "TIU-C11-20" and not r["isSubtotal"])
    assert set(other["ppmByPeriod"].values()) == {0}


def test_cause_model_monthly_rows(cause_run):
    model_rows = {m["model"]: m["ppmByPeriod"] for m in cause_run.result.cause_monthly_tab["modelMonthlyRows"]}
    assert model_rows["BRS-161016S08ZZ"] == {"M:202604": 2250, "M:202603": 1500}
    assert model_rows["TIU-C11-20"] == {"M:202604": 0, "M:202603": 0}
    assert list(model_rows)[:3] == ["BRS-161016S08ZZ", "MSU-L20S15-07", "MSM-X526/X626B"]
