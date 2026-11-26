"""Records shared by every feature. Port of PortalGNLAB.Web/Services/Models.cs (same field meaning)."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from typing import Any


@dataclass
class SubGroupRecord:
    """세그룹 (recursive tree). An empty name is the "기본" bucket."""

    name: str = ""
    line_shifts: list[str] = field(default_factory=list)
    sub_groups: list[SubGroupRecord] = field(default_factory=list)

    def all_line_shifts(self) -> list[str]:
        """Depth-first flattening of line_shifts across this node and all descendants."""
        result = list(self.line_shifts)
        for sub in self.sub_groups:
            result.extend(sub.all_line_shifts())
        return result


@dataclass
class MidGroupRecord:
    material: str = ""  # 중그룹 (MAKTX)
    sub_groups: list[SubGroupRecord] = field(default_factory=list)

    @property
    def line_shifts(self) -> list[str]:
        """Flattened view across the whole sub-group subtree (C# MidGroupRecord.LineShifts)."""
        result: list[str] = []
        for sub in self.sub_groups:
            result.extend(sub.all_line_shifts())
        return result


@dataclass
class ModelGroupRecord:
    id: int = 0
    name: str = ""  # 대그룹 이름
    product_group: str = "ETC"  # SPK / UNIT / MODULE / TWS / ETC
    sort_order: int = 0
    mid_groups: list[MidGroupRecord] = field(default_factory=list)


@dataclass
class WeeklyReportFormSettingRecord:
    row_key: str = ""
    is_visible: bool = True
    display_mode: str = "B-GROUP"
    product_name: str = ""
    baseline_dec2025: float | None = None
    baseline_apr2026: float | None = None
    target: float | None = None
    action: str = ""
    sort_order: int = -1
    updated_at: str = ""


@dataclass
class ReportRequest:
    """Port of BmesReports/BmesReportModels.cs BmesReportRequest."""

    start_date: date
    end_date: date
    groups: list[ModelGroupRecord]
    weekly_form_settings: dict[str, WeeklyReportFormSettingRecord] = field(default_factory=dict)
    # Values the .NET app read from NgRateSettingsService / app settings (plant code, etc.).
    # Each feature documents the keys it reads; missing keys use the .NET default.
    settings: dict[str, Any] = field(default_factory=dict)


def sub_group_from_json(data: dict[str, Any]) -> SubGroupRecord:
    return SubGroupRecord(
        name=data.get("name", "") or "",
        line_shifts=list(data.get("lineShifts", []) or []),
        sub_groups=[sub_group_from_json(s) for s in data.get("subGroups", []) or []],
    )


def sub_group_to_json(sub: SubGroupRecord) -> dict[str, Any]:
    return {
        "name": sub.name,
        "lineShifts": list(sub.line_shifts),
        "subGroups": [sub_group_to_json(s) for s in sub.sub_groups],
    }


def model_group_from_json(data: dict[str, Any]) -> ModelGroupRecord:
    return ModelGroupRecord(
        id=int(data.get("id", 0)),
        name=data.get("name", "") or "",
        product_group=data.get("productGroup", "ETC") or "ETC",
        sort_order=int(data.get("sortOrder", 0)),
        mid_groups=[
            MidGroupRecord(
                material=m.get("material", "") or "",
                sub_groups=[sub_group_from_json(s) for s in m.get("subGroups", []) or []],
            )
            for m in data.get("midGroups", []) or []
        ],
    )


def model_group_to_json(group: ModelGroupRecord) -> dict[str, Any]:
    return {
        "id": group.id,
        "name": group.name,
        "productGroup": group.product_group,
        "sortOrder": group.sort_order,
        "midGroups": [
            {"material": m.material, "subGroups": [sub_group_to_json(s) for s in m.sub_groups]}
            for m in group.mid_groups
        ],
    }
