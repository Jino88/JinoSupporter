"""Shared test helpers for the NG Rate chain: fixture cases and small hand-built requests."""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Any

from pgl.bmes_report.contracts import NgRateChainResult
from pgl.bmes_report.ngrate_chain import build
from pgl.models import (
    ReportRequest,
    WeeklyReportFormSettingRecord,
    model_group_from_json,
)
from pgl.tool_client import FixtureToolClient

FIXTURES = Path(__file__).parent / "fixtures"
CASE_NAMES = ["boundary_week_month", "boundary_year", "window_split", "plant_error"]

COLUMNS = [
    "AUFNR", "WERKS", "VERID_TX", "ZSHIF", "WDATE", "MATNR", "MAKTX", "KTSCH", "KTSCH_TX", "ZCODE", "ZCODE_TX",
    "INQTY_O", "USEYN", "NGQTY_O", "INQTY", "NGQTY", "PLNFL", "VORNR", "ERNAM", "ERDAT", "VERID",
]


@dataclass
class Run:
    result: NgRateChainResult | None
    logs: list[tuple[str, str]] = field(default_factory=list)
    client: FixtureToolClient | None = None

    def lines(self, stage: str) -> list[str]:
        return [m for s, m in self.logs if s == stage]


def load_case(name: str) -> dict[str, Any]:
    return json.loads((FIXTURES / f"case_{name}.json").read_text(encoding="utf-8"))


def load_golden(name: str) -> dict[str, Any]:
    return json.loads((FIXTURES / f"golden_{name}.json").read_text(encoding="utf-8"))


def weekly_settings(raw: dict[str, Any]) -> dict[str, WeeklyReportFormSettingRecord]:
    return {
        key: WeeklyReportFormSettingRecord(
            row_key=key, display_mode=value["displayMode"], target=value.get("target")
        )
        for key, value in raw.items()
    }


def request_from_case(case: dict[str, Any]) -> ReportRequest:
    req = case["request"]
    return ReportRequest(
        start_date=date.fromisoformat(req["startDate"]),
        end_date=date.fromisoformat(req["endDate"]),
        groups=[model_group_from_json(g) for g in req["groups"]],
        weekly_form_settings=weekly_settings(req["weeklyFormSettings"]),
        settings=req["settings"],
    )


def client_from_case(case: dict[str, Any]) -> FixtureToolClient:
    return FixtureToolClient({"AI_TOOL_00055": [(c["parameters"], c["payload"]) for c in case["toolCalls"]]})


def run_request(request: ReportRequest, client: FixtureToolClient) -> Run:
    run = Run(result=None, client=client)
    run.result = build(request, client, lambda stage, message: run.logs.append((stage, message)))
    return run


def run_case(name: str) -> Run:
    case = load_case(name)
    return run_request(request_from_case(case), client_from_case(case))


# ── Small hand-built requests ───────────────────────────────────────────────────

def tool_row(
    day: str, ngqty: int, inqty: int, *, line: str = "L01", material: str = "MAT-A", code: str = "100",
    process: str = "Proc1", ng: str = "NG1", shift: str = "D", plant: str = "3200", order: str = "WO1",
) -> list[Any]:
    """One AI_TOOL_00055 row in COLUMNS order."""
    return [
        order, plant, line, shift, day, "M" + material, material, code, process, "C1", ng, inqty, "Y", ngqty, inqty,
        ngqty, "000001", "0010", "tester", day, "0001",
    ]


def payload(rows: list[list[Any]]) -> dict[str, Any]:
    if not rows:
        return {"toolName": "AI_TOOL_00055", "result": "E", "message": "IVDT_M_018 no result", "resultSets": []}
    return {"toolName": "AI_TOOL_00055", "result": "S", "message": "", "resultSets": [{"columns": COLUMNS, "rows": rows}]}


def single_window_client(start: str, end: str, rows: list[list[Any]]) -> FixtureToolClient:
    """A client answering one window per plant: the rows of that plant."""
    recordings = []
    for plant in ("3200", "3220"):
        params = {"ZTYPE": "S", "WERKS": plant, "FRDAT": start, "STDAT": end}
        recordings.append((params, payload([r for r in rows if r[1] == plant])))
    return FixtureToolClient({"AI_TOOL_00055": recordings})


def simple_groups(material: str = "MAT-A", group: str = "GRP", lines: tuple[str, ...] = ("L01",)) -> list:
    return [model_group_from_json({
        "id": 1, "name": group, "productGroup": "SPK", "sortOrder": 1,
        "midGroups": [{"material": material, "subGroups": [
            {"name": "", "lineShifts": [f"{material}_{ln}" for ln in lines], "subGroups": []}]}],
    })]


def simple_request(
    start: str, end: str, *, material: str = "MAT-A", group: str = "GRP", process: str = "Proc1",
    process_type: str = "MAIN", code: str = "100", form_settings: dict | None = None,
) -> ReportRequest:
    return ReportRequest(
        start_date=date.fromisoformat(start),
        end_date=date.fromisoformat(end),
        groups=simple_groups(material, group),
        weekly_form_settings=weekly_settings(form_settings or {}),
        settings={"routingRows": [
            {"modelName": material, "processCode": code, "processName": process, "processType": process_type}]},
    )


_MASK_MS = re.compile(r"\d[\d,]* ms")
_MASK_HANDLE = re.compile(r"ngrate-data/\d{8}-\d{6}-\d+")


def mask(line: str) -> str:
    """Same masking as the C# golden test: timings and the data handle."""
    return _MASK_HANDLE.sub("<handle>", _MASK_MS.sub("N ms", line))
