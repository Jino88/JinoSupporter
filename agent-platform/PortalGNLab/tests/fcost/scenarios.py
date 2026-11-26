"""Builds the Tool answers (AI_TOOL_00001 views P / G / V) and the request for the F-COST comparison scenarios.

`python tests/fcost/scenarios.py` (run from agent-platform/PortalGNLab) writes tests/fcost/fixtures/<name>.input.json.
The same input files feed the Python tests and the C# golden test (PortalGNLAB.Db.Tests/BmesReportFCostGoldenTests.cs),
which writes <name>.golden.json from the real .NET calculation code."""
from __future__ import annotations

import json
from datetime import date, timedelta
from pathlib import Path
from typing import Any

FIXTURES = Path(__file__).resolve().parent / "fixtures"
TOOL = "AI_TOOL_00001"
OK = {"result": "S", "message": ""}

# (MatnrTx, ModNoTx, VeridTx, MATNR code, product group)
MATERIALS = [
    ("SPK-100", "M01", "L01", "10000001", "SPK"),
    ("SPK-100", "M02", "L02", "10000002", "SPK"),
    ("SPK-200", "D3L", "D3L-A", "10000003", "SPK"),
    ("SPK-200", "D3R", "D3R-A", "10000004", "SPK"),
    ("SPK-200", "X01", "X01-A", "10000005", "SPK"),
    ("UNIT-1", "U01", "UL1", "10000006", "UNIT"),
    ("UNIT-1", "U02", "UL2", "10000007", "UNIT"),
    ("ZZZ-9", "Z01", "ZL1", "10000008", "ETC"),  # in no model group
]

GROUPS = [
    {"id": 2, "name": "UNIT", "productGroup": "UNIT", "sortOrder": 2, "midGroups": [
        {"material": "UNIT-1", "subGroups": [
            {"name": "U-A", "lineShifts": ["UNIT-1_U01"], "subGroups": []},
            {"name": "U-B", "lineShifts": ["UNIT-1_UL2"], "subGroups": []}]}]},
    {"id": 1, "name": "SPK", "productGroup": "SPK", "sortOrder": 1, "midGroups": [
        {"material": "SPK-100", "subGroups": [
            {"name": "", "lineShifts": ["SPK-100_M01", "SPK-100_L01", "SPK-100_L02"], "subGroups": []}]},
        {"material": "SPK-200", "subGroups": [
            {"name": "D3", "lineShifts": [], "subGroups": [
                {"name": "L", "lineShifts": ["SPK-200_D3L"], "subGroups": []},
                {"name": "R", "lineShifts": ["spk-200_d3r"], "subGroups": []}]},
            {"name": "ETC", "lineShifts": ["SPK-200_X01"], "subGroups": []}]}]},
    {"id": 3, "name": "EMPTY", "productGroup": "ETC", "sortOrder": 3, "midGroups": [
        {"material": "EMP-1", "subGroups": [{"name": "E", "lineShifts": ["EMP-1_E01"], "subGroups": []}]}]},
]


def _iso(day: date) -> str:
    return day.isoformat()


def _day_value(index: int, day: date) -> tuple[float, float]:
    inp = 1000.0 * (1 + index) + (day.toordinal() * 37 + index * 101) % 900
    rate = 0.5 + ((day.toordinal() * 13 + index * 7) % 40) / 10.0
    return round(inp, 3), round(inp * rate / 100.0, 3)


def _sum_days(index: int, first: date, last: date) -> tuple[float, float]:
    inp = cost = 0.0
    day = first
    while day <= last:
        i, c = _day_value(index, day)
        inp += i
        cost += c
        day += timedelta(days=1)
    return round(inp, 3), round(cost, 3)


def _period_defs(query: date) -> list[tuple[str, str, str, str, date, date]]:
    """COL0001..COL0014 of a query date: 7 days, 4 weeks, 3 months -> (ZCOLN, ZPVTT, ZPVTT_TX, PDATE, first, last)."""
    defs = []
    for n in range(7):
        d = query - timedelta(days=n)
        defs.append((f"COL{n + 1:04d}", d.strftime("%Y%m%d"), d.strftime("%m-%d"), d.strftime("%Y%m%d"), d, d))
    monday = query - timedelta(days=query.weekday())
    for n in range(4):
        start = monday - timedelta(days=7 * n)
        year, week, _ = start.isocalendar()
        last = min(query, start + timedelta(days=6))
        defs.append((f"COL{8 + n:04d}", f"{year}-{week:02d}", f"{year % 100:02d}-W{week:02d}", f"{year}{week:02d}", start, last))
    first = date(query.year, query.month, 1)
    for n in range(3):
        y, m = divmod(first.year * 12 + first.month - 1 - n, 12)
        start = date(y, m + 1, 1)
        ny, nm = divmod(y * 12 + m + 1, 12)
        last = min(query, date(ny, nm + 1, 1) - timedelta(days=1))
        defs.append((f"COL{12 + n:04d}", f"{y}{m + 1:02d}", f"{y % 100:02d}-{m + 1:02d}", f"{y}{m + 1:02d}", start, last))
    return defs


P_COLUMNS = [
    "FACCO_TX", "PRDGR_TX", "VERID_TX", "MODNO_TX", "ASSEM_TX", "ABCHG_TX", "MCODE_TX", "MATNR_TX", "ZTYPE_TX",
    "TSORT", "ZSORT", "ZTYPE", "FACCO", "WERKS", "PRDGR", "MODNO", "VERID", "ABCHG", "CAT01", "MATNR", "ASSEM",
    "TWSYN", "ZVALU",
] + [f"COL{i:04d}" for i in range(1, 15)]
PERIOD_COLUMNS = ["ZCOLN", "ZPVTT", "ZPVTT_TX", "PDATE"]
ZTYPE_TX = {"INAMT": "Input Amount", "FCOST": "F-Cost", "FRATE": "F-Cost Rate(%)"}


def _fmt(value: float) -> str:
    return f"{value:.3f}"


def p_answer(query: date) -> dict[str, Any]:
    """AI_TOOL_00001 view P for one query date: a Total triplet, then one INAMT/FCOST/FRATE triplet per material
    (the metadata text only on the INAMT row, as BMES sends it)."""
    defs = _period_defs(query)
    rows: list[list[Any]] = []
    totals = [[0.0, 0.0] for _ in defs]
    per_material = []
    for index, _material in enumerate(MATERIALS):
        values = []
        for n, (_c, _z, _t, _p, first, last) in enumerate(defs):
            inp, cost = _sum_days(index, first, last)
            values.append((inp, cost))
            totals[n][0] += inp
            totals[n][1] += cost
        per_material.append(values)
    # The GN total also holds amounts of models the report does not list, so the report has a remainder.
    totals = [[round(i * 1.03 + 500.0, 3), round(c * 1.04 + 20.0, 3)] for i, c in totals]

    def triplet(meta: dict[str, str], values: list[tuple[float, float]], order: int) -> None:
        for ztype, pick in (("INAMT", 0), ("FCOST", 1), ("FRATE", 2)):
            row = {name: "" for name in P_COLUMNS}
            row.update({"TSORT": f"{order:04d}", "ZSORT": ZTYPE_TX[ztype][:1], "ZTYPE": ztype,
                        "ZTYPE_TX": ZTYPE_TX[ztype]})
            if ztype == "INAMT":
                row.update(meta)
            for n, (inp, cost) in enumerate(values):
                value = inp if pick == 0 else cost if pick == 1 else (cost / inp * 100.0 if inp > 0 else 0.0)
                row[f"COL{n + 1:04d}"] = _fmt(round(value, 3))
            rows.append([row[name] for name in P_COLUMNS])

    triplet({"FACCO_TX": "GN", "FACCO": "GN", "MATNR_TX": "Total", "WERKS": "3200"}, [(i, c) for i, c in totals], 0)
    for index, (matnr_tx, modno_tx, verid_tx, code, group) in enumerate(MATERIALS):
        triplet({
            "FACCO_TX": "GN", "PRDGR_TX": group, "VERID_TX": verid_tx, "MODNO_TX": modno_tx, "MATNR_TX": matnr_tx,
            "FACCO": "GN", "WERKS": "3200", "PRDGR": group, "MODNO": modno_tx, "VERID": verid_tx, "MATNR": code,
        }, per_material[index], index + 1)

    grid = {"columns": P_COLUMNS, "rows": rows}
    periods = {"columns": PERIOD_COLUMNS, "rows": [[c, z, t, p] for c, z, t, p, _f, _l in defs]}
    return {**OK, "toolName": TOOL, "resultSets": [grid, periods]}


G_COLUMNS = [
    "FACCO_TX", "CPTYP_TX", "ZTYPE_TX", "ZTOTE", "ZSORT_01", "ZSORT_02", "ZSORT_03", "ZSORT_04", "CPTYP", "TSORT",
    "ZSORT", "FACCO", "ZTYPE", "CHK",
] + [f"COL{i:04d}" for i in range(1, 15)]


def g_answer(query: date) -> dict[str, Any]:
    """AI_TOOL_00001 view G: the core-parts total (marked "Total") and two part types, in triplets."""
    defs = _period_defs(query)
    rows = []

    def triplet(first_meta: dict[str, str], base: float, order: int) -> None:
        for ztype in ("INAMT", "FCOST", "FRATE"):
            row: dict[str, Any] = {name: "" for name in G_COLUMNS}
            row.update({"ZTYPE": ztype, "ZTYPE_TX": ZTYPE_TX[ztype], "TSORT": f"{order:04d}"})
            if ztype == "INAMT":
                row.update(first_meta)
            for n, (_c, _z, _t, _p, first, last) in enumerate(defs):
                days = (last - first).days + 1
                inp = base * days + n
                cost = inp * (0.8 + (n % 5) / 10.0) / 100.0
                value = inp if ztype == "INAMT" else cost if ztype == "FCOST" else cost / inp * 100.0
                text: str | None = f"{value:,.3f}" if ztype == "FCOST" else f"{value:.4f}"
                if ztype == "FCOST" and n == 6:
                    text = None  # a blank cell reads as null
                row[f"COL{n + 1:04d}"] = text
            rows.append([row[name] for name in G_COLUMNS])

    triplet({"FACCO_TX": "Total", "CPTYP_TX": "Total", "FACCO": "GN", "ZTOTE": "1"}, 40000.0, 1)
    triplet({"FACCO_TX": "GN", "CPTYP_TX": "Magnet", "FACCO": "GN", "CPTYP": "MG"}, 9000.0, 2)
    triplet({"FACCO_TX": "GN", "CPTYP_TX": "Coil", "FACCO": "GN", "CPTYP": "CL"}, 7000.0, 3)
    grid = {"columns": G_COLUMNS, "rows": rows}
    periods = {"columns": PERIOD_COLUMNS, "rows": [[c, z, t, p] for c, z, t, p, _f, _l in defs]}
    return {**OK, "toolName": TOOL, "resultSets": [grid, periods]}


V_NAME_COLUMNS = ["Product Code", "Product Name", "Material Code", "Material Name", "Standard", "Actual"]
V_COLUMNS = ["FACCO", "WERKS", "VERID", "MATNR", "ASSEM", "ZPVTT", "INAMT", "FCAMT"]


def v_answer(period_keys: list[str]) -> dict[str, Any]:
    """AI_TOOL_00001 view V: standard and actual input per product x line x material x period."""
    products = {"P-SPK100": ("SPK-100", ["L01", "L02"]), "P-SPK200": ("SPK-200", ["D3L", "D3R"]),
                "P-UNIT1": ("UNIT-1", ["U01", "UL2"]), "P-ZZZ9": ("ZZZ-9", ["Z01"])}
    materials = {"RM-001": "Magnet ring", "RM-002": "Voice coil", "RM-003": "Cone"}
    names, data = [], []
    for code, (name, _lines) in products.items():
        for mat, mat_name in materials.items():
            names.append([code, name, mat, mat_name, "1,000", "2,000"])
    seed = 0
    for code, (_name, lines) in products.items():
        for line in lines:
            for mat in materials:
                for key in period_keys:
                    seed += 1
                    standard = 100000 + seed * 1000
                    actual = standard + ((seed * 7919) % 5000) * (1 if seed % 4 else -3) + 0.5
                    data.append(["GN", "3200", line, code, mat, key, f"{standard}.000", f"{actual}"])
    data.append(["GN", "3100", "L01", "P-SPK100", "RM-001", period_keys[0], "1000", "999999"])  # other plant
    data.append(["GN", "3200", "L01", "P-SPK100", "RM-001", "2025-52", "1000", "999999"])  # period not asked
    return {**OK, "toolName": TOOL, "resultSets": [
        {"columns": V_NAME_COLUMNS, "rows": names}, {"columns": V_COLUMNS, "rows": data}]}


def _trend(ppm_by_group: dict[str, dict[str, float]]) -> dict[str, Any]:
    return {"groupSummary": {
        group: [{"processType": "Etc", "isTotal": False, "ppm": {"x": 1.0}},
                {"processType": "TOTAL", "isTotal": True, "ppm": ppm}]
        for group, ppm in ppm_by_group.items()}}


def _recording(params: dict[str, Any], payload: dict[str, Any]) -> dict[str, Any]:
    return {"params": params, "payload": payload}


def _p_call(day: date) -> dict[str, Any]:
    return {"ZTYPE": "P", "SDATE": _iso(day), "ZGUBN": "D", "FACCO": "GN"}


def _g_call(day: date) -> dict[str, Any]:
    return {"ZTYPE": "G", "SDATE": _iso(day), "ZGUBN": "D", "FACCO": "GN"}


def _error(message: str) -> dict[str, Any]:
    return {"result": "E", "message": message, "toolName": TOOL, "resultSets": []}


def mixed() -> dict[str, Any]:
    """24 days: day, week (W16-W19, W16 and W19 partial) and month (April, May) columns; one failed and one empty
    P day, one failed G date, a trend with fallbacks, target rates and action items."""
    start, end = date(2026, 4, 13), date(2026, 5, 6)
    tool = []
    day = start
    while day <= end:
        if day == date(2026, 4, 20):
            payload = _error("MSG0001207 simulated failure")
        elif day == date(2026, 4, 21):
            payload = {"result": "E", "message": "IVDT_M_018 no result", "toolName": TOOL, "resultSets": []}
        else:
            payload = p_answer(day)
        tool.append(_recording(_p_call(day), payload))
        day += timedelta(days=1)
    for q in (date(2026, 4, 13), date(2026, 4, 15), date(2026, 5, 6)):
        tool.append(_recording(_g_call(q), _error("MSG0000404 core parts down") if q == date(2026, 4, 15) else g_answer(q)))
    weeks = ["2026-16", "2026-17", "2026-18", "2026-19"]
    tool.append(_recording({"ZTYPE": "V", "SDATE": "2026-05-10", "ZGUBN": "W", "FACCO": "GN"}, v_answer(weeks)))
    tool.append(_recording({"ZTYPE": "V", "SDATE": "2026-05-31", "ZGUBN": "M", "FACCO": "GN"}, v_answer(["202604", "202605"])))

    spk = {"W:202619": 4800.5, "W:202618": 5200.0, "W:202617": 0.0, "W:202616": 4100.0,
           "M:202605": 4900.0, "M:202604": 5000.0, "2026-05-06": 4700.0, "2026-19": 4800.5}
    trend = _trend({
        "SPK": spk,
        "SPK::SPK-100": {"W:202619": 3000.0, "W:202618": 3300.0, "M:202605": 3100.0, "M:202604": 3200.0},
        "SPK::SPK-200": {"W:202619": 6500.0, "W:202618": 6000.0, "M:202605": 6200.0},
        "UNIT": {"W:202619": 8000.0, "W:202618": 7500.0, "M:202605": 7700.0, "M:202604": 7600.0},
        "UNIT::UNIT-1": {"W:202619": 8100.0, "W:202618": 7400.0, "M:202605": 7800.0, "M:202604": 7500.0},
    })
    return {
        "name": "mixed",
        "request": {
            "startDate": _iso(start), "endDate": _iso(end), "groups": GROUPS,
            "settings": {
                "FCostWeeklyReport:BaselineRate": "6.5",
                "FCostWeeklyReport:FirstTargetRate": "1.8",
                "FCostWeeklyReport:ActionItems": "모델 정렬 확인\r\n\r\n  X526/626 기본값 점검  \n",
                "FCostWeeklyReport:ModelTargetRates": json.dumps(
                    {"SPK-100": 3000, " UNIT-1 ": 9000, "SPK-200": 0, "": 5, "NOPE": 1}),
            },
        },
        "trend": trend,
        "tool": tool,
    }


def degraded() -> dict[str, Any]:
    """6 days with no trend (target-defect-rate from the F-COST rates), core parts and raw breakdown unavailable."""
    start, end = date(2026, 5, 1), date(2026, 5, 6)
    tool = []
    day = start
    while day <= end:
        tool.append(_recording(_p_call(day), p_answer(day)))
        day += timedelta(days=1)
    for q in (start, end):
        tool.append(_recording(_g_call(q), _error("MSG0000404 core parts down")))
    tool.append(_recording({"ZTYPE": "V", "SDATE": "2026-05-06", "ZGUBN": "W", "FACCO": "GN"}, _error("MSG0000500 view V down")))
    tool.append(_recording({"ZTYPE": "V", "SDATE": "2026-05-31", "ZGUBN": "M", "FACCO": "GN"}, _error("MSG0000500 view V down")))
    return {
        "name": "degraded",
        "request": {"startDate": _iso(start), "endDate": _iso(end), "groups": GROUPS, "settings": {}},
        "trend": None,
        "tool": tool,
    }


SCENARIOS = {"mixed": mixed, "degraded": degraded}


def main() -> None:
    FIXTURES.mkdir(exist_ok=True)
    for name, build in SCENARIOS.items():
        path = FIXTURES / f"{name}.input.json"
        path.write_text(json.dumps(build(), ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
        print(path, path.stat().st_size)


if __name__ == "__main__":
    main()
