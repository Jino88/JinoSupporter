"""The one way features read BMES data: a PLATFORM_API Tool call (https://api.bujeon.com).

On the AGENT server every request runs with the signed-in person's own `api` object
(bujeon_api.login_web), so Tools answer with that person's permissions. Features receive a
ToolClient and never log in, open the BMES web or a BMES database themselves.

Port of the result handling in PortalGNLAB.Web/Services/Bmes/BmesApi.cs and BmesToolRows.cs.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Protocol

# Longest period one call may cover (BmesApi.MaxPeriodMonths, measured 2026-10-29).
MAX_PERIOD_MONTHS = 3

# "No result" is a normal empty answer, not a failure.
NO_RESULT_CODE = "IVDT_M_018"


class ToolError(Exception):
    """A Tool answered B (bad parameter) or E (error other than "no result"), or the call failed."""

    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code


@dataclass
class ToolResultSet:
    columns: list[str]
    rows: list[list[Any]]

    def column(self, name: str) -> int:
        """Index of a column, case-insensitive; -1 when absent (BmesApiResultSet.Column)."""
        lowered = name.lower()
        for i, col in enumerate(self.columns):
            if col.lower() == lowered:
                return i
        return -1

    def records(self) -> list[dict[str, Any]]:
        return [dict(zip(self.columns, row)) for row in self.rows]


@dataclass
class ToolResult:
    tool_name: str
    result: str  # S success, B parameter problem, E no result / error
    message: str = ""
    result_sets: list[ToolResultSet] = field(default_factory=list)

    @property
    def is_empty(self) -> bool:
        return self.result == "E" and NO_RESULT_CODE in (self.message or "")


class ToolClient(Protocol):
    def execute(self, tool_name: str, parameters: dict[str, Any], language: str = "EN") -> ToolResult:
        """Run one Tool. Returns S results and empty "no result" answers; raises ToolError otherwise."""
        ...


def parse_execute_response(tool_name: str, payload: dict[str, Any]) -> ToolResult:
    """Build a ToolResult from a /api/v1/tools/execute JSON answer
    ({result, message, resultSets:[{columns, rows}]})."""
    sets = []
    for raw in payload.get("resultSets") or []:
        columns = [c if isinstance(c, str) else str(c.get("name", "")) for c in raw.get("columns") or []]
        rows = [list(r.values()) if isinstance(r, dict) else list(r) for r in raw.get("rows") or []]
        sets.append(ToolResultSet(columns=columns, rows=rows))
    return ToolResult(
        tool_name=tool_name,
        result=str(payload.get("result", "")),
        message=str(payload.get("message", "") or ""),
        result_sets=sets,
    )


def checked(result: ToolResult) -> ToolResult:
    """Apply BmesApi.ExecuteAsync's rule: S or "no result" pass, B and other E raise."""
    if result.result == "S" or result.is_empty:
        return result
    code = "BAD_PARAMETER" if result.result == "B" else "TOOL_ERROR"
    raise ToolError(code, f"{result.tool_name}: {result.message}")


class ApiObjectToolClient:
    """ToolClient over the signed-in person's bujeon_api `api` object (api.execute).

    The shape of api.execute's answer is taken from https://api.bujeon.com/llms.txt (r.result,
    r.message, r.records()); check it against bujeon_api.py once the samples are unzipped.
    """

    def __init__(self, api: Any):
        self._api = api

    def execute(self, tool_name: str, parameters: dict[str, Any], language: str = "EN") -> ToolResult:
        raw = self._api.execute(tool_name, parameters)
        if isinstance(raw, dict):
            return checked(parse_execute_response(tool_name, raw))
        payload = getattr(raw, "raw", None) or getattr(raw, "data", None)
        if isinstance(payload, dict) and "resultSets" in payload:
            return checked(parse_execute_response(tool_name, payload))
        records = list(raw.records()) if hasattr(raw, "records") else []
        columns = list(records[0].keys()) if records else []
        result = ToolResult(
            tool_name=tool_name,
            result=str(getattr(raw, "result", "")),
            message=str(getattr(raw, "message", "") or ""),
            result_sets=[ToolResultSet(columns=columns, rows=[[r.get(c) for c in columns] for r in records])],
        )
        return checked(result)


class FixtureToolClient:
    """ToolClient for tests: answers from recorded {tool_name: [(parameters, payload), ...]}.

    A call matches the first recorded entry whose parameters equal the call's parameters;
    an entry with parameters None matches any call to that Tool. Every call is kept in `calls`.
    """

    def __init__(self, recordings: dict[str, list[tuple[dict[str, Any] | None, dict[str, Any]]]]):
        self._recordings = recordings
        self.calls: list[tuple[str, dict[str, Any]]] = []

    def execute(self, tool_name: str, parameters: dict[str, Any], language: str = "EN") -> ToolResult:
        self.calls.append((tool_name, dict(parameters)))
        for expected, payload in self._recordings.get(tool_name, []):
            if expected is None or expected == parameters:
                return checked(parse_execute_response(tool_name, payload))
        raise ToolError("NO_FIXTURE", f"{tool_name}: no recorded answer for {parameters}")
