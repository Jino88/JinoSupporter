"""Writes the input fixtures (tests/ngrate/fixtures/case_*.json) the NG Rate chain tests feed in.

A case is a request (period, model groups, weekly form settings, settings) plus the recorded
AI_TOOL_00055 view S answers per (plant, window). The same files are read by the C# golden test
(PortalGNLAB.Db.Tests/BmesReportNgRateGoldenTests.cs), which writes golden_<case>.json next to them.

Run from agent-platform/PortalGNLab:  python tests/ngrate/make_fixtures.py
The data is seeded, so re-running rewrites identical files.
"""
from __future__ import annotations

import json
import random
import zlib
from datetime import date, timedelta
from pathlib import Path

FIXTURES = Path(__file__).parent / "fixtures"

COLUMNS = [
    "AUFNR", "WERKS", "VERID_TX", "ZSHIF", "WDATE", "MATNR", "MAKTX", "KTSCH", "KTSCH_TX", "ZCODE", "ZCODE_TX",
    "INQTY_O", "USEYN", "NGQTY_O", "INQTY", "NGQTY", "PLNFL", "VORNR", "ERNAM", "ERDAT", "VERID",
]

ROUTING = [
    # modelName, processCode, processName, processType
    ("BRS-161016S08ZZ", "100", "Hearing Test", "FUNCTION"),
    ("BRS-161016S08ZZ", "110", "SIGMA TEST", "FUNCTION"),
    ("BRS-161016S08ZZ", "200", "VP CD VISION INSPECTION", "SUB"),
    ("BRS-161016S08ZZ", "300", "LONG EDGE V/P VISUAL INSPECTION", "MAIN"),
    ("MSM-X626B", "100", "Hearing Test", "FUNCTION"),
    ("MSM-X626B", "120", "BAKO TEST", "FUNCTION"),
    ("TIU-C11-20", "500", "Hearing Test", "FUNCTION"),
    ("TIU-C11-20", "510", "Frame Gluing Inspection AI", "MAIN"),
    ("TIU-C11-20", "520", "VP Dome Vision Inspection", "SUB"),
    ("", "900", "Visual Inspection", "VISUAL"),  # model-less row: the ("", code, name) lookup
]
REASONS = [
    ("Hearing Test", "Noise Defect", "AWF"),
    ("hearing test", "Touch Defect", "조립 설비 트러블"),  # matched case-insensitively
    ("SIGMA TEST", "THD", "원자재"),
    ("VP CD VISION INSPECTION", "Offset", ""),  # empty reason → Other
    ("BAKO TEST", "R&B NG", "개발 ISSUE 미 종결"),
]

# (material, line, plant, [(code, process name, [ng names])])
LINES = [
    ("BRS-161016S08ZZ", "L01", "3200", [("100", "Hearing Test", ["Noise Defect", "Touch Defect"]),
                                         ("110", "SIGMA TEST", ["THD", "SPL"]),
                                         ("200", "VP CD VISION INSPECTION", ["VP CD separate", "Offset"])]),
    ("BRS-161016S08ZZ", "L02", "3200", [("100", "Hearing Test", ["Noise Defect"]),
                                         ("300", "LONG EDGE V/P VISUAL INSPECTION", ["Separate VP"])]),
    ("BRS-161016S08ZZ", "L03", "3200", [("200", "VP CD VISION INSPECTION", ["Offset"]),
                                         ("999", "Unmapped Step", ["Other"])]),
    ("MSM-X626B", "L10", "3220", [("100", "Hearing Test", ["Noise Defect", "Touch Defect"]),
                                   ("120", "BAKO TEST", ["R&B NG"]),
                                   ("900", "Visual Inspection", ["Upper damage"])]),
    ("TIU-C11-20", "A1", "3220", [("500", "Hearing Test", ["Noise", "Low sound"]),
                                   ("510", "Frame Gluing Inspection AI", ["Offset  bonding", "Over glue FS"]),
                                   ("520", "VP Dome Vision Inspection", ["NG 'over' bond"])]),
    ("TIU-C11-20", "A2", "3220", [("510", "Frame Gluing Inspection AI", ["Offset  bonding"])]),
    ("OTHER-MODEL", "L99", "3200", [("100", "Hearing Test", ["Noise Defect"])]),  # not in any group
]

GROUPS = [
    {
        "id": 1, "name": "SPK-A", "productGroup": "SPK", "sortOrder": 1,
        "midGroups": [
            {"material": "BRS-161016S08ZZ", "subGroups": [
                {"name": "", "lineShifts": ["BRS-161016S08ZZ_L01"], "subGroups": []},
                {"name": "B1", "lineShifts": ["BRS-161016S08ZZ_L02"],
                 "subGroups": [{"name": "B1a", "lineShifts": ["BRS-161016S08ZZ_L03"], "subGroups": []}]},
            ]},
            {"material": "MSM-X626B", "subGroups": [
                {"name": "", "lineShifts": ["MSM-X626B_L10"], "subGroups": []},
            ]},
        ],
    },
    {
        "id": 2, "name": "TWS-B", "productGroup": "TWS", "sortOrder": 2,
        "midGroups": [
            {"material": "TIU-C11-20", "subGroups": [
                {"name": "", "lineShifts": ["TIU-C11-20_A1", "TIU-C11-20_A2"], "subGroups": []},
            ]},
        ],
    },
]

WEEKLY_FORM_SETTINGS = {
    "weekly:model:SPK-A::MSM-X626B": {"displayMode": "Group", "target": 1500.0},
    "weekly:model:TWS-B::TIU-C11-20": {"displayMode": "B-GROUP", "target": 800.0},
}


def daterange(start: date, end: date):
    for i in range((end - start).days + 1):
        yield start + timedelta(days=i)


def make_rows(rng: random.Random, days: list[date], extra_rows: list[dict] | None = None) -> list[dict]:
    rows: list[dict] = []
    order = 1000
    for day in days:
        for material, line, plant, processes in LINES:
            for code, process, ng_names in processes:
                for shift in ("D", "N"):
                    if rng.random() < 0.25:
                        continue
                    inqty = rng.randint(2000, 20000)
                    order += 1
                    for ng_name in ng_names:
                        ngqty = 0 if rng.random() < 0.3 else rng.randint(1, 40)
                        rows.append({
                            "AUFNR": f"WO{order}", "WERKS": plant, "VERID_TX": line, "ZSHIF": shift,
                            "WDATE": day.isoformat(), "MATNR": f"M{material}", "MAKTX": material, "KTSCH": code,
                            "KTSCH_TX": process, "ZCODE": f"C{zlib.crc32(ng_name.encode()) % 97}", "ZCODE_TX": ng_name,
                            "INQTY_O": inqty, "USEYN": "Y" if rng.random() < 0.9 else "H", "NGQTY_O": ngqty,
                            "INQTY": inqty, "NGQTY": ngqty, "PLNFL": "000001", "VORNR": "0010",
                            "ERNAM": "tester", "ERDAT": day.isoformat(), "VERID": "0001",
                        })
    rows.extend(extra_rows or [])
    return rows


def duplicate_rows(base: dict) -> list[dict]:
    """Rows sharing one dedupe key, one per NgRateService.ResolveRow rule."""
    def variant(order: str, inqty: int, ngqty: int, ng_name: str) -> dict:
        row = dict(base)
        row.update({"AUFNR": order, "INQTY_O": inqty, "NGQTY_O": ngqty, "INQTY": inqty, "NGQTY": ngqty, "ZCODE_TX": ng_name})
        return row

    return [
        variant("DUP1", 5000, 12, "Noise Defect"), variant("DUP1B", 5000, 12, "Noise Defect"),  # identical → keep B
        variant("DUP2", 5000, 9, "Touch Defect"), variant("DUP2B", 8000, 9, "Touch Defect"),  # larger input wins
        variant("DUP3", 6000, 0, "THD"), variant("DUP3B", 6000, 7, "THD"),  # one NG zero → the non-zero
        variant("DUP4", 6000, 4, "SPL"), variant("DUP4B", 6000, 5, "SPL"), variant("DUP4C", 6000, 6, "SPL"),  # merged: sum
    ]


def window_calls(rows: list[dict], windows: list[tuple[date, date]], plants=("3200", "3220"), fail: dict | None = None):
    """Recorded AI_TOOL_00055 answers per (plant, window): rows whose WDATE falls in the window."""
    calls = []
    for plant in plants:
        for start, end in windows:
            params = {"ZTYPE": "S", "WERKS": plant, "FRDAT": start.isoformat(), "STDAT": end.isoformat()}
            if fail and fail.get(plant):
                calls.append({"parameters": params, "payload": fail[plant]})
                continue
            chosen = [
                r for r in rows
                if r["WERKS"] == plant and (start.isoformat() <= r["WDATE"] <= end.isoformat() or r.get("_always"))
            ]
            if not chosen:
                calls.append({"parameters": params, "payload": {
                    "toolName": "AI_TOOL_00055", "result": "E", "message": "IVDT_M_018 no result", "resultSets": []}})
                continue
            main = {"columns": COLUMNS, "rows": [[r[c] for c in COLUMNS] for r in chosen]}
            decoy = {"columns": ["WERKS", "COUNT"], "rows": [[plant, len(chosen)]]}  # another result set: FindSet skips it
            calls.append({"parameters": params, "payload": {
                "toolName": "AI_TOOL_00055", "result": "S", "message": "", "resultSets": [decoy, main]}})
    return calls


def case(name: str, description: str, start: date, end: date, windows, rows, **kwargs) -> dict:
    return {
        "name": name,
        "description": description,
        "request": {
            "startDate": start.isoformat(),
            "endDate": end.isoformat(),
            "groups": GROUPS,
            "weeklyFormSettings": WEEKLY_FORM_SETTINGS,
            "settings": {
                "routingRows": [
                    {"modelName": m, "processCode": c, "processName": n, "processType": t} for m, c, n, t in ROUTING
                ],
                "reasonRows": [{"processName": p, "ngName": n, "reason": r} for p, n, r in REASONS],
            },
        },
        "expectedWindows": [[s.isoformat(), e.isoformat()] for s, e in windows],
        "toolCalls": window_calls(rows, windows, **kwargs),
    }


def main() -> None:
    FIXTURES.mkdir(parents=True, exist_ok=True)
    cases = []

    # A: a week (03-30 Mon … 04-05 Sun) that straddles March / April, two full weeks around it.
    start, end = date(2026, 3, 25), date(2026, 4, 8)
    rng = random.Random(20260325)
    # WDATE before the request (the Tool filters on the W/O date, not WDATE): Daily keeps it, Weekly drops it.
    stray = [dict(r, _always=True) for r in make_rows(random.Random(1), [date(2026, 2, 27)])[:6]]
    base = next(r for r in make_rows(random.Random(2), [date(2026, 4, 1)]) if r["VERID_TX"] == "L01" and r["KTSCH"] == "100")
    cases.append(case(
        "boundary_week_month",
        "Request 03-25..04-08: week W:202614 (03-30..04-05) crosses March/April; M:202603 and M:202604; "
        "stray row before the request; dedupe rules.",
        start, end, [(start, end)],
        make_rows(rng, list(daterange(start, end))) + stray + duplicate_rows(base),
    ))

    # B: a week that crosses the year (Dec 29-31 are W:202553, Jan 1-4 W:202601 under the FirstDay rule).
    start, end = date(2025, 12, 22), date(2026, 1, 11)
    rng = random.Random(20251222)
    cases.append(case(
        "boundary_year",
        "Request 2025-12-22..2026-01-11: calendar week splits into W:202553 and W:202601 (no ISO week 53 bounds).",
        start, end, [(start, end)], make_rows(rng, list(daterange(start, end))),
    ))

    # C: more than three months → two 3-month windows per plant, sparse dates.
    start, end = date(2025, 11, 20), date(2026, 3, 5)
    rng = random.Random(20251120)
    days = [date(2025, 11, 20), date(2025, 12, 3), date(2025, 12, 31), date(2026, 1, 1), date(2026, 1, 15),
            date(2026, 2, 3), date(2026, 2, 19), date(2026, 2, 20), date(2026, 3, 2), date(2026, 3, 5)]
    windows = [(date(2025, 11, 20), date(2026, 2, 19)), (date(2026, 2, 20), date(2026, 3, 5))]
    cases.append(case(
        "window_split",
        "Request 2025-11-20..2026-03-05 is longer than MAX_PERIOD_MONTHS: two windows per plant; months Nov..Mar.",
        start, end, windows, make_rows(rng, days),
    ))

    # D: plant 3220 answers an error → warning, the report is built from 3200 only.
    start, end = date(2026, 3, 25), date(2026, 4, 8)
    rng = random.Random(20260326)
    cases.append(case(
        "plant_error",
        "Plant 3220 answers E (not 'no result'): logged as [WARN], rows of 3200 only.",
        start, end, [(start, end)], make_rows(rng, list(daterange(start, end))),
        fail={"3220": {"toolName": "AI_TOOL_00055", "result": "E", "message": "SERVER_DOWN", "resultSets": []}},
    ))

    for c in cases:
        path = FIXTURES / f"case_{c['name']}.json"
        path.write_text(json.dumps(c, ensure_ascii=False, indent=1) + "\n", encoding="utf-8", newline="\n")
        rows = sum(len(call["payload"]["resultSets"][-1]["rows"]) for call in c["toolCalls"] if call["payload"]["resultSets"])
        print(path.name, "rows:", rows)


if __name__ == "__main__":
    main()
