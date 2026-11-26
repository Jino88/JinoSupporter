"""Small scenarios whose expected values are worked out by hand from the C# code (file:line in the comments).

Scenario: 2026-05-04 (Mon) .. 2026-05-05 (Tue). Report columns (FCostReportService.BuildPeriodColumns,
FCostReportService.cs:156-205): index 0 day 05-05, 1 day 05-04, 2 week 2026-19 (PDate 202619), 3 month 202605.
Rows of the day pulls hold the values in COL0001 (the day), COL0008 (the week so far), COL0012 (the month so far)."""
from __future__ import annotations

import json
from datetime import date

import pytest

from pgl.bmes_report import fcost_chain
from pgl.bmes_report.contracts import NgRateTrend, SummaryPivotRow
from pgl.models import MidGroupRecord, ModelGroupRecord, ReportRequest, SubGroupRecord
from pgl.tool_client import FixtureToolClient

from .scenarios import OK, P_COLUMNS, PERIOD_COLUMNS, TOOL

START, END = date(2026, 5, 4), date(2026, 5, 5)


def triplet(meta, inp, cost, rate):
    """INAMT / FCOST / FRATE rows; inp/cost/rate = (day, week, month) values of the query date's COL1, COL8, COL12."""
    rows = []
    for ztype, values in (("INAMT", inp), ("FCOST", cost), ("FRATE", rate)):
        row = {name: "" for name in P_COLUMNS}
        row.update({"ZTYPE": ztype, "TSORT": "1"})
        if ztype == "INAMT":
            row.update(meta)
        row["COL0001"], row["COL0008"], row["COL0012"] = (str(v) for v in values)
        rows.append([row[name] for name in P_COLUMNS])
    return rows


MAT_A = {"MATNR_TX": "SPK-1", "MODNO_TX": "M1", "VERID_TX": "L1", "MATNR": "1001", "MODNO": "M1"}
MAT_B = {"MATNR_TX": "ZZZ", "MODNO_TX": "Z1", "VERID_TX": "ZL", "MATNR": "1002", "MODNO": "Z1"}
TOTAL = {"MATNR_TX": "Total"}


def p_payload(query, a, b, total):
    """a / b / total: ((inp), (cost), (rate)) triplets for the three value columns."""
    rows = triplet(TOTAL, *total) + triplet(MAT_A, *a) + triplet(MAT_B, *b)
    d = query.strftime("%Y%m%d")
    periods = [
        ["COL0001", d, query.strftime("%m-%d"), d],
        ["COL0008", "2026-19", "26-W19", "202619"],
        ["COL0012", "202605", "26-05", "202605"],
    ]
    return {**OK, "toolName": TOOL, "resultSets": [
        {"columns": P_COLUMNS, "rows": rows}, {"columns": PERIOD_COLUMNS, "rows": periods}]}


def hand_client():
    day4 = p_payload(date(2026, 5, 4),
                     ((800, 800, 800), (40, 40, 40), (5, 5, 5)),
                     ((500, 500, 500), (10, 10, 10), (2, 2, 2)),
                     ((1500, 1500, 1500), (80, 80, 80), (5, 5, 5)))
    day5 = p_payload(date(2026, 5, 5),
                     ((1000, 1800, 1800), (50, 90, 90), (5, 5, 5)),
                     ((500, 1000, 1000), (10, 20, 20), (2, 2, 2)),
                     ((2000, 3500, 3500), (100, 180, 180), (4.5, 4.5, 4.5)))
    return FixtureToolClient({TOOL: [
        ({"ZTYPE": "P", "SDATE": "2026-05-04", "ZGUBN": "D", "FACCO": "GN"}, day4),
        ({"ZTYPE": "P", "SDATE": "2026-05-05", "ZGUBN": "D", "FACCO": "GN"}, day5),
    ]})  # no view G / V answers: those sources are unavailable


def groups():
    return [ModelGroupRecord(id=1, name="G", sort_order=1, mid_groups=[
        MidGroupRecord(material="Mid", sub_groups=[SubGroupRecord(name="S", line_shifts=["SPK-1_M1"])])])]


def trend(**ppm_by_key):
    return NgRateTrend(group_summary={
        key: [SummaryPivotRow("Etc", {"x": 9.0}, False), SummaryPivotRow("TOTAL", ppm, True)]
        for key, ppm in ppm_by_key.items()})


def build(trend_value=None, settings=None):
    logs = []
    request = ReportRequest(START, END, groups(), settings=settings or {})
    result = fcost_chain.build(request, hand_client(), trend_value, lambda s, m: logs.append((s, m)))
    return result, logs


KEYS = ["2026-05-05", "2026-05-04", "W:202619", "M:202605"]


def test_periods_mix_day_week_month_columns():
    result, _ = build()
    periods = result.fcost_dataset["periods"]
    assert [(p["key"], p["kind"], p["header"], p["sortOrder"], p["sourceIndex"]) for p in periods] == [
        ("2026-05-05", "date", "05-05", 0, 0),
        ("2026-05-04", "date", "05-04", 1, 1),
        ("W:202619", "week", "26-W19", 2, 2),
        ("M:202605", "month", "26-05", 3, 3),
    ]
    # BmesReportProjection.PeriodBounds (BmesReportProjection.cs:114-143): day +1, ISO week Monday +7, month +1 month
    assert [(p["startDate"], p["endDateExclusive"]) for p in periods] == [
        ("2026-05-05", "2026-05-06"), ("2026-05-04", "2026-05-05"), ("2026-05-04", "2026-05-11"),
        ("2026-05-01", "2026-06-01")]
    assert [(p["sourceCode"], p["sourcePDate"]) for p in periods] == [
        ("20260505", "20260505"), ("20260504", "20260504"), ("2026-19", "202619"), ("202605", "202605")]


def test_totals_hierarchy_materials_and_remainder():
    result, _ = build()
    ds = result.fcost_dataset
    # ComputeTotals (BmesFCostReportCalculationService.cs:467-479): the GN total block when it has input and cost
    assert ds["totals"]["inputQtyByPeriod"] == dict(zip(KEYS, [2000, 1500, 3500, 3500]))
    assert ds["totals"]["fcostUsdByPeriod"] == dict(zip(KEYS, [100, 80, 180, 180]))
    # ComputeTotalRates (:504-529): only material A is mapped, its FRATE 5 weighted by its input
    assert ds["totals"]["ratePercentByPeriod"] == dict(zip(KEYS, [5, 5, 5, 5]))

    assert [m["displayName"] for m in ds["materials"]] == ["M1 / SPK-1", "Z1 / ZZZ"]  # by input sum desc (FCostReportService.cs:40-43)
    assert [m["displayName"] for m in ds["unmappedMaterials"]] == ["Z1 / ZZZ"]
    material_a = ds["materials"][0]
    assert material_a["inputQtyByPeriod"] == dict(zip(KEYS, [1000, 800, 1800, 1800]))
    assert material_a["sourceRatePercentByPeriod"] == dict(zip(KEYS, [5, 5, 5, 5]))
    assert (material_a["productGroup"], material_a["modelNo"], material_a["material"], material_a["verid"]) == (
        None, "M1", "SPK-1", "L1")

    # hierarchy: one mid row, one S1 row; the sub-group has an empty path so no S2 row (BuildHierarchy :531-573)
    assert [(r["rowId"], r["parentRowId"], r["depth"], r["display"], r["ngGroupKey"], r["matchedMaterialCount"])
            for r in ds["hierarchyRows"]] == [
        ("M::G::Mid", None, 0, "Mid", "G::Mid", 1),
        ("S1::M::G::Mid::S", "M::G::Mid", 1, "S", "G::Mid::S", 1),
    ]

    # trend rows (:342-416): group G, then the remainder row = total - shown (:418-462)
    g, rest = ds["trendRows"]
    assert (g["rowId"], g["groupName"], g["ngGroupKey"]) == ("G::G", "G", "G")
    assert g["inputQtyByPeriod"] == dict(zip(KEYS, [1000, 800, 1800, 1800]))
    assert g["fcostSharePercentByPeriod"] == dict(zip(KEYS, [50, 50, 50, 50]))  # 50/100, 40/80, 90/180
    assert g["ngPpmByPeriod"] == dict.fromkeys(KEYS, 0)  # no trend
    assert (rest["rowId"], rest["modelName"], rest["groupName"], rest["ngGroupKey"]) == (
        "M::__BMES_REMAINDER__", "기타_누락", "", "")
    assert rest["inputQtyByPeriod"] == dict(zip(KEYS, [1000, 700, 1700, 1700]))
    assert rest["fcostUsdByPeriod"] == dict(zip(KEYS, [50, 40, 90, 90]))
    assert rest["fcostSharePercentByPeriod"] == dict(zip(KEYS, [50, 50, 50, 50]))


def test_target_defect_rate_with_trend():
    trend_value = trend(**{
        "G::Mid": {"2026-05-05": 1234.5, "W:202619": 4000.0, "M:202605": 3500.0},
        "G": {"W:202619": 3000.0, "M:202605": 2000.0},
    })
    settings = {
        "FCostWeeklyReport:ModelTargetRates": json.dumps({"Mid": 2000}),
        "FCostWeeklyReport:BaselineRate": "7.25",
    }
    result, logs = build(trend_value, settings)
    target = result.fcost_dataset["targetDefectRate"]
    (row,) = target["rows"]
    assert row["modelName"] == "Mid" and row["targetPpm"] == 2000
    # LookupTrendPpm (:792-810): the day key hits, 05-04 has no value anywhere -> 0
    assert row["actualPpmByPeriod"] == dict(zip(KEYS, [1234.5, 0, 4000, 3500]))
    assert row["achievementPercent"] == 2000 / 4000 * 100  # target / latest week ppm (:255-264)
    assert target["defaultBaselineRatePercent"] == 7.25
    assert target["defaultTargetRatePercent"] == [2.0, 0.7]
    assert target["actionItems"] == ["목표불량률 모델 정렬 161016, X526/626 기본값 T/F 체크"]
    # TotalActualPpmByPeriod (:308-313) = total rate * 10_000
    assert target["totalActualPpmByPeriod"] == dict(zip(KEYS, [50000] * 4))
    # trend row ngPpm uses the group name key "G"
    assert result.fcost_dataset["trendRows"][0]["ngPpmByPeriod"] == dict(zip(KEYS, [0, 0, 3000, 2000]))
    assert ("F-COST", "Reusing Daily NG Rate trend summary.") in logs


def test_target_defect_rate_without_trend_uses_fcost_rates():
    result, logs = build(None, {"FCostWeeklyReport:ModelTargetRates": json.dumps({"Mid": 25000})})
    (row,) = result.fcost_dataset["targetDefectRate"]["rows"]
    # :270-295 without a trend: depth-0 hierarchy rows, ResolveRate(source rate 5) * 10_000
    assert row["modelName"] == "Mid"
    assert row["actualPpmByPeriod"] == dict.fromkeys(KEYS, 50000)
    assert row["achievementPercent"] == 25000 / 50000 * 100
    assert not any("Reusing Daily" in message for _, message in logs)


@pytest.mark.parametrize("raw, expected", [
    ("not json", None),
    ('{"Mid": "2000"}', None),  # a string is not a double for Dictionary<string,double>
    ('{"Mid": 2000, " Mid ": 3000}', None),  # duplicate key after Trim: ToDictionary throws, caught -> empty
    ('{"Mid": 2000, "": 5}', 2000),
    ("null", None),
    ("", None),
])
def test_model_target_rates_parsing(raw, expected):
    result, _ = build(trend(**{"G::Mid": {"W:202619": 4000.0}}), {"FCostWeeklyReport:ModelTargetRates": raw})
    (row,) = result.fcost_dataset["targetDefectRate"]["rows"]
    assert row["targetPpm"] == expected
    assert row["achievementPercent"] == (None if expected is None else expected / 4000 * 100)


def test_action_items_and_numeric_settings():
    result, _ = build(None, {
        "FCostWeeklyReport:ActionItems": "a\r\n\r\n  b \nc",
        "FCostWeeklyReport:FirstTargetRate": 1.5,
        "FCostWeeklyReport:SecondTargetRate": "abc",
        "FCostWeeklyReport:BaselineRate": "",
    })
    target = result.fcost_dataset["targetDefectRate"]
    assert target["actionItems"] == ["a", "b", "c"]
    assert target["defaultTargetRatePercent"] == [1.5, 0.7]  # unparsable text falls back to the default
    assert target["defaultBaselineRatePercent"] == 6.12


def test_kpi_values_and_warnings():
    trend_value = trend(**{"G": {"W:202619": 3000.0, "M:202605": 2000.0}})
    result, _ = build(trend_value)
    kpi = result.kpi_tab
    # KPI periods: weeks and months only, by start date then month first (BmesKpiReportCalculationService.cs:28-33)
    assert [p["key"] for p in kpi["periods"]] == ["M:202605", "W:202619"]  # same start 05-01 vs 05-04
    metrics = {m["id"]: {line["kind"]: line for line in m["lines"]} for m in kpi["metrics"]}
    main = metrics["main-excess-material-cost"]
    # total FRATE row of the 05-05 pull: 4.5 (week and month); cost = total FCOST 180
    assert main["actual"]["valuesByPeriod"] == {"M:202605": 4.5, "W:202619": 4.5}
    assert main["achievement"]["valuesByPeriod"]["W:202619"] == 1.0 / 4.5 * 100
    assert main["excess-cost"]["valuesByPeriod"] == {"M:202605": 180, "W:202619": 180}
    assert main["sales-share"]["valuesByPeriod"] == {"M:202605": None, "W:202619": None}
    defect = metrics["main-process-defect-improvement"]
    assert defect["actual"]["valuesByPeriod"] == {"M:202605": 2000, "W:202619": 3000}
    assert defect["achievement"]["valuesByPeriod"]["W:202619"] == 40000 / 3000 * 100
    # no core parts and no IPG: both warnings, lines null (kpi service :15-26), IPG annual value null
    assert [(w["code"], w["source"], w["retryable"]) for w in result.kpi_warnings] == [
        ("kpi-core-parts-unavailable", "kpi-core-parts", True), ("kpi-ipg-unavailable", "kpi-ipg", True)]
    internal = metrics["internalized-excess-material-cost"]
    assert internal["actual"]["valuesByPeriod"] == {"M:202605": None, "W:202619": None}
    ipg = metrics["ipg-process-defect-improvement"]
    assert ipg["actual"]["annualValue"] is None and set(ipg["actual"]["valuesByPeriod"].values()) == {None}
    assert [m["baselineValue"] for m in kpi["metrics"]] == [1.79, 0.95, 73934, 1403]
    assert [m["targetValue"] for m in kpi["metrics"]] == [1.0, 0.76, 40000, 1000]


def test_core_parts_and_ipg_missing_log_lines():
    _, logs = build()
    messages = [m for s, m in logs if s == "F-COST"]
    assert {s for s, _ in logs} == {"F-COST"}
    # orchestrator LoadCorePartsAsync (BmesReportOrchestrator.cs:164-166, 198-199), views G have no recorded answer
    assert "[WARN] 2026-05-04: AI_TOOL_00001: no recorded answer for {'ZTYPE': 'G', 'SDATE': '2026-05-04', " \
           "'ZGUBN': 'D', 'FACCO': 'GN'}" in messages
    assert "[WARN] MES072410 KPI snapshot is unavailable." in messages
    assert "[WARN] MES050032 KPI source is unavailable." in messages
    # view V has no recorded answer either: BmesFCostReportCalculationService.cs:182-190
    assert "[WARN] FCOST raw material breakdown unavailable." in messages
    assert [w["code"] for w in result_warnings()] == ["fcost-raw-breakdown-unavailable"]
    assert result_warnings()[0] == {
        "code": "fcost-raw-breakdown-unavailable", "message": "FCOST raw material breakdown is unavailable.",
        "source": "fcost", "retryable": True}


def result_warnings():
    return build()[0].fcost_warnings


def test_end_after_today_is_clamped_and_start_after_end_fails(monkeypatch):
    from pgl.bmes_report.fcost_chain import dotnet

    monkeypatch.setattr(dotnet, "_today_override", date(2026, 5, 5))
    logs = []
    request = ReportRequest(START, date(2026, 5, 20), groups())
    fcost_chain.build(request, hand_client(), None, lambda s, m: logs.append(m))
    assert "Report ready: 2026-05-04 - 2026-05-05." in logs
    assert any(m.startswith("[2/2] 2026-05-05") for m in logs)

    monkeypatch.setattr(dotnet, "_today_override", date(2026, 5, 1))
    with pytest.raises(ValueError, match="start date must be before or equal to end date"):
        fcost_chain.build(request, hand_client(), None, lambda s, m: None)
