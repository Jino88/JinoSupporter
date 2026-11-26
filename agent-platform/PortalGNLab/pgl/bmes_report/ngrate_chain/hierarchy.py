"""Group → Mid → Sub → LineShift mappings and the hierarchy reports.

Port of NgRateModeSupport.BuildGroupMappings, ModelGroupPickerHelpers.SubGroupKeyOf /
BuildSubLeafMapping and HierReportSupport.cs (HierReportBuilder.BuildAsync, HierPpmLookup).
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date

from ...models import ModelGroupRecord, SubGroupRecord
from ..contracts import model_key
from .fetch import NgRateDataSet
from .report import (
    Log,
    NgRateReport,
    RequestSnapshot,
    create_request_snapshot,
    generate_report,
)


def sub_group_key_of(group_name: str, material: str, sub: SubGroupRecord) -> str:
    segment = "<default>" if not sub.name else sub.name
    return f"{group_name}::{material}::{segment}"


def sub_leaf_key_of(group_name: str, material: str, path: str) -> str:
    return f"{group_name}::{material}::{path}"


def build_sub_leaf_mapping(
    group_name: str,
    material: str,
    sub: SubGroupRecord,
    parent_path: str,
    mapping: dict[str, str],
    leaf_list: list[str],
) -> None:
    node_name = sub.name or ""
    path = parent_path if node_name == "" else (node_name if parent_path == "" else parent_path + "::" + node_name)
    if node_name != "" and sub.line_shifts:
        leaf_key = sub_leaf_key_of(group_name, material, path)
        if leaf_key not in leaf_list:
            leaf_list.append(leaf_key)
        for ls in sub.line_shifts:
            if ls:
                mapping[ls] = leaf_key
    for child in sub.sub_groups:
        build_sub_leaf_mapping(group_name, material, child, path, mapping, leaf_list)


def _add_distinct(items: list[str], value: str) -> None:
    if value and value not in items:
        items.append(value)


@dataclass
class GroupMappings:
    """NgRateGroupMappings (the Weekly tab reads mid_mapping and line_shift_list)."""

    group_mapping: dict[str, str] = field(default_factory=dict)
    mid_mapping: dict[str, str] = field(default_factory=dict)
    sub1_mapping: dict[str, str] = field(default_factory=dict)
    sub2_mapping: dict[str, str] = field(default_factory=dict)
    line_shift_mapping: dict[str, str] = field(default_factory=dict)
    group_list: list[str] = field(default_factory=list)
    mid_list: list[str] = field(default_factory=list)
    sub1_list: list[str] = field(default_factory=list)
    sub2_list: list[str] = field(default_factory=list)
    line_shift_list: list[str] = field(default_factory=list)

    @property
    def has_data(self) -> bool:
        return bool(self.group_mapping)


def build_group_mappings(selected_groups: list[ModelGroupRecord]) -> GroupMappings:
    m = GroupMappings()
    for group in selected_groups:
        _add_distinct(m.group_list, group.name)
        for mid in group.mid_groups:
            mid_key = model_key(group.name, mid.material)
            _add_distinct(m.mid_list, mid_key)
            for sub in mid.sub_groups:
                sub1_key = sub_group_key_of(group.name, mid.material, sub)
                _add_distinct(m.sub1_list, sub1_key)
                for ls in sub.all_line_shifts():
                    if ls:
                        m.sub1_mapping[ls] = sub1_key
                build_sub_leaf_mapping(group.name, mid.material, sub, "", m.sub2_mapping, m.sub2_list)
            for ls in mid.line_shifts:
                if not ls:
                    continue
                m.group_mapping[ls] = group.name
                m.mid_mapping[ls] = mid_key
                m.line_shift_mapping[ls] = ls
                _add_distinct(m.line_shift_list, ls)
    return m


@dataclass
class HierReports:
    by_group: NgRateReport | None = None  # LS → group, also LS → mid / sub / leaf / LS keys (one summary)
    by_mid: NgRateReport | None = None  # LS → "Group::Material", with reason rows and raw maps
    by_sub1: NgRateReport | None = None
    by_sub2: NgRateReport | None = None
    by_ls: NgRateReport | None = None
    groups: list[ModelGroupRecord] = field(default_factory=list)
    mid_mapping: dict[str, str] = field(default_factory=dict)
    line_shifts: list[str] = field(default_factory=list)
    snapshot: RequestSnapshot | None = None

    @property
    def has_data(self) -> bool:
        return self.by_group is not None and bool(self.groups)


class HierPpmLookup:
    """HierPpmLookup: IsTotal row PPM of a report for a group key and period key (0 when missing)."""

    def __init__(self, hier: HierReports):
        self._hier = hier

    @staticmethod
    def _read(report: NgRateReport | None, key: str, col_key: str) -> float:
        if report is None:
            return 0.0
        for row in report.group_summary.get(key) or []:
            if row.is_total:
                return row.ppm.get(col_key, 0.0)
        return 0.0

    def mid(self, group_name: str, material: str, col_key: str) -> float:
        return self._read(self._hier.by_mid, f"{group_name}::{material}", col_key)

    def sub1(self, key: str, col_key: str) -> float:
        return self._read(self._hier.by_sub1, key, col_key)

    def sub2(self, key: str, col_key: str) -> float:
        return self._read(self._hier.by_sub2, key, col_key)

    def ls(self, line_shift: str, col_key: str) -> float:
        return self._read(self._hier.by_ls, line_shift, col_key)


def build_hier_reports(
    ds: NgRateDataSet,
    selected_groups: list[ModelGroupRecord],
    progress: Log,
    period_start: date | None = None,
    period_end: date | None = None,
    include_mid_detail_report: bool = False,
) -> HierReports:
    """HierReportBuilder.BuildAsync (the two reports run one after the other here)."""
    if not selected_groups:
        return HierReports()

    mapping: dict[str, str] = {}
    mid_mapping: dict[str, str] = {}
    sub_mapping: dict[str, str] = {}
    sub_leaf_mapping: dict[str, str] = {}
    ls_mapping: dict[str, str] = {}
    group_list: list[str] = []
    mid_list: list[str] = []
    sub_list: list[str] = []
    sub_leaf_list: list[str] = []
    ls_list: list[str] = []

    for g in selected_groups:
        if g.name not in group_list:
            group_list.append(g.name)
        for mid in g.mid_groups:
            mat_key = f"{g.name}::{mid.material}"
            if mat_key not in mid_list:
                mid_list.append(mat_key)
            for sub in mid.sub_groups:
                sub_key = sub_group_key_of(g.name, mid.material, sub)
                if sub_key not in sub_list:
                    sub_list.append(sub_key)
                for ls in sub.all_line_shifts():
                    if ls:
                        sub_mapping[ls] = sub_key
                build_sub_leaf_mapping(g.name, mid.material, sub, "", sub_leaf_mapping, sub_leaf_list)
            for ls in mid.line_shifts:
                if not ls:
                    continue
                mapping[ls] = g.name
                mid_mapping[ls] = mat_key
                ls_mapping[ls] = ls
                if ls not in ls_list:
                    ls_list.append(ls)

    if not mapping:
        return HierReports()

    progress("─── Building Group/Mid/Sub hierarchy reports")
    all_mapping: dict[str, list[str]] = {}
    for table in (mapping, mid_mapping, sub_mapping, sub_leaf_mapping, ls_mapping):
        for line_shift, group_name in table.items():
            if not line_shift or not group_name:
                continue
            members = all_mapping.setdefault(line_shift, [])
            if group_name not in members:
                members.append(group_name)

    all_group_names: list[str] = []
    for name in group_list + mid_list + sub_list + sub_leaf_list + ls_list:
        if name not in all_group_names:
            all_group_names.append(name)

    progress(
        "Starting hierarchy summary and Mid detail reports in parallel."
        if include_mid_detail_report
        else "Starting hierarchy summary report."
    )
    snapshot = create_request_snapshot(ds, period_start, period_end, progress)

    def labelled(label: str) -> Log:
        def report(value: str) -> None:
            if value == "Report complete.":
                progress(f"{label} complete.")
            else:
                progress(f"[{label}] {value}")

        return report

    summary = generate_report(
        ds, list(all_mapping), all_group_names, all_mapping, labelled("Hierarchy summary"),
        period_start, period_end, summary_only=True, weighted_group_summary=True, snapshot=snapshot,
    )
    if include_mid_detail_report:
        by_mid = generate_report(
            ds, list(mid_mapping), mid_list, {k: [v] for k, v in mid_mapping.items()}, labelled("Mid detail"),
            period_start, period_end, snapshot=snapshot,
        )
    else:
        by_mid = summary

    return HierReports(
        by_group=summary,
        by_mid=by_mid,
        by_sub1=summary if sub_list else None,
        by_sub2=summary if sub_leaf_list else None,
        by_ls=summary if ls_list else None,
        groups=list(selected_groups),
        mid_mapping=dict(mid_mapping),
        line_shifts=list(ls_list),
        snapshot=snapshot,
    )
