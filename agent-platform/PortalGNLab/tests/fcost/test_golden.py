"""The Python F-COST chain gives the same JSON as the .NET code for the same Tool answers.

The expected values are tests/fcost/fixtures/<name>.golden.json, written by the .NET calculation code
(PortalGNLAB.Db.Tests/BmesReportFCostGoldenTests.cs) from the same <name>.input.json."""
from __future__ import annotations

import json
import math
from typing import Any

import pytest

from pgl.bmes_report import fcost_chain

from .helpers import client_from, load_golden, load_input, request_from, trend_from


def run(name: str):
    data = load_input(name)
    logs: list[tuple[str, str]] = []
    result = fcost_chain.build(request_from(data), client_from(data), trend_from(data), lambda s, m: logs.append((s, m)))
    return data, result, logs


def diff(expected: Any, actual: Any, path: str = "$") -> list[str]:
    """Differences between two JSON values; numbers compare equal when they are the same double."""
    if isinstance(expected, dict) and isinstance(actual, dict):
        out = []
        for key in sorted(set(expected) | set(actual)):
            if key not in expected:
                out.append(f"{path}.{key}: unexpected key")
            elif key not in actual:
                out.append(f"{path}.{key}: missing key")
            else:
                out += diff(expected[key], actual[key], f"{path}.{key}")
        return out
    if isinstance(expected, list) and isinstance(actual, list):
        if len(expected) != len(actual):
            return [f"{path}: length {len(expected)} != {len(actual)}"]
        out = []
        for i, (e, a) in enumerate(zip(expected, actual)):
            out += diff(e, a, f"{path}[{i}]")
        return out
    if isinstance(expected, bool) or isinstance(actual, bool) or expected is None or actual is None:
        return [] if expected is actual else [f"{path}: {expected!r} != {actual!r}"]
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        return [] if float(expected) == float(actual) or (
            math.isnan(expected) and math.isnan(actual)) else [f"{path}: {expected!r} != {actual!r}"]
    return [] if expected == actual else [f"{path}: {expected!r} != {actual!r}"]


@pytest.mark.parametrize("name", ["mixed", "degraded"])
def test_result_json_equals_dotnet_golden(name):
    _data, result, _logs = run(name)
    golden = load_golden(name)
    actual = json.loads(json.dumps({
        "fcostDataset": result.fcost_dataset,
        "kpiTab": result.kpi_tab,
        "fcostWarnings": result.fcost_warnings,
        "kpiWarnings": result.kpi_warnings,
    }))
    assert diff(golden, actual) == []


def test_golden_files_exercise_what_they_claim():
    mixed = load_golden("mixed")
    kinds = {p["kind"] for p in mixed["fcostDataset"]["periods"]}
    assert kinds == {"date", "week", "month"}
    assert mixed["fcostDataset"]["rawBreakdown"] is not None
    assert [r["modelName"] for r in mixed["fcostDataset"]["targetDefectRate"]["rows"]]  # trend based rows
    degraded = load_golden("degraded")
    assert degraded["fcostDataset"]["rawBreakdown"] is None
    assert [w["code"] for w in degraded["fcostWarnings"]] == ["fcost-raw-breakdown-unavailable"]
    assert [w["code"] for w in degraded["kpiWarnings"]] == ["kpi-core-parts-unavailable", "kpi-ipg-unavailable"]
