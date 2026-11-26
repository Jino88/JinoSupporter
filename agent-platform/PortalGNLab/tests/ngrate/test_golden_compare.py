"""Python result JSON == C# result JSON for the same recorded AI_TOOL_00055 answers.

golden_<case>.json is written by PortalGNLAB.Db.Tests/BmesReportNgRateGoldenTests.cs (the real C# Daily /
cause-share / Weekly services fed with the same recorded answers); see that file for what it covers and
what it cannot (the static HTTP call itself).
"""
import pytest

from ngrate_helpers import CASE_NAMES, load_golden, mask, run_case


@pytest.fixture(scope="module", params=CASE_NAMES)
def compared(request):
    return request.param, run_case(request.param), load_golden(request.param)


def test_daily_tab_equals_csharp(compared):
    _, run, golden = compared
    assert run.result.daily_tab == golden["dailyTab"]


def test_cause_monthly_tab_equals_csharp(compared):
    _, run, golden = compared
    assert run.result.cause_monthly_tab == golden["causeMonthlyTab"]


def test_weekly_tab_equals_csharp(compared):
    _, run, golden = compared
    assert run.result.weekly_tab == golden["weeklyTab"]


def test_trend_by_mid_group_summary_equals_csharp(compared):
    _, run, golden = compared
    actual = {
        key: [{"processType": r.process_type, "isTotal": r.is_total, "ppm": r.ppm} for r in rows]
        for key, rows in run.result.trend_by_mid.group_summary.items()
    }
    assert actual == golden["trendGroupSummary"]


def test_report_and_weekly_log_lines_equal_csharp(compared):
    """The C# lines of the hierarchy / weekly part (order-independent, timings masked)."""
    _, run, golden = compared
    daily = run.lines("Daily")
    after_fetch = daily[daily.index(next(m for m in daily if m.startswith("Using NG data: "))) + 1:]
    assert sorted(mask(m) for m in after_fetch) == golden["logs"]["daily"]
    assert sorted(mask(m) for m in run.lines("Weekly")) == golden["logs"]["weekly"]


def test_golden_is_not_vacuous(compared):
    """Guard against comparing two empty reports."""
    _, run, golden = compared
    daily, cause, weekly = golden["dailyTab"], golden["causeMonthlyTab"], golden["weeklyTab"]
    assert len(daily["periods"]) > 5 and len(daily["summaryRows"]) >= 5
    assert any(v for row in daily["summaryRows"] for v in row["ppmByPeriod"].values())
    assert any(section["reasonRows"] for section in daily["modelSections"])
    assert any(v for row in cause["rows"] for v in row["ppmByPeriod"].values())
    assert any(v for row in cause["rows"] for v in row["weightedPpmByPeriod"].values())
    assert weekly["topDefects"] and weekly["targetRows"] and weekly["trendSeries"]
    assert run.result.trend_by_mid.group_summary
