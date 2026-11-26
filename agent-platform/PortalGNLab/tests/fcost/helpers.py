"""Shared loading of the scenario input files for the F-COST tests."""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path
from typing import Any

from pgl.bmes_report.contracts import NgRateTrend, SummaryPivotRow
from pgl.models import ReportRequest, model_group_from_json
from pgl.tool_client import FixtureToolClient

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def load_input(name: str) -> dict[str, Any]:
    return json.loads((FIXTURES / f"{name}.input.json").read_text(encoding="utf-8"))


def load_golden(name: str) -> dict[str, Any]:
    return json.loads((FIXTURES / f"{name}.golden.json").read_text(encoding="utf-8"))


def client_from(data: dict[str, Any]) -> FixtureToolClient:
    recordings: dict[str, list] = {}
    for item in data["tool"]:
        recordings.setdefault("AI_TOOL_00001", []).append((item["params"], item["payload"]))
    return FixtureToolClient(recordings)


def request_from(data: dict[str, Any]) -> ReportRequest:
    raw = data["request"]
    return ReportRequest(
        start_date=date.fromisoformat(raw["startDate"]),
        end_date=date.fromisoformat(raw["endDate"]),
        groups=[model_group_from_json(g) for g in raw["groups"]],
        settings=dict(raw.get("settings", {})),
    )


def trend_from(data: dict[str, Any]) -> NgRateTrend | None:
    if data["trend"] is None:
        return None
    return NgRateTrend(group_summary={
        key: [SummaryPivotRow(r["processType"], dict(r["ppm"]), r["isTotal"]) for r in rows]
        for key, rows in data["trend"]["groupSummary"].items()
    })
