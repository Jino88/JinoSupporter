"""원인 비중 (cause share) tab — port of BmesCauseMonthlyCalculationService.Calculate → CauseMonthlyTabDto JSON."""
from __future__ import annotations

import math
import re
from typing import Any, Iterator

from ...models import ModelGroupRecord
from ..contracts import model_key
from .cause_catalog import CATALOG, CauseCatalogRow
from .common import finite, normalize_key, null_if_blank
from .daily import report_periods
from .hierarchy import HierReports
from .report import NgRateReport

_INT = re.compile(r"^\s*[+-]?\d+\s*$")
_NUMBER = re.compile(r"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$")


def _loose_match(left: str, right: str) -> bool:
    left_key, right_key = normalize_key(left), normalize_key(right)
    return left_key != "" and right_key != "" and (
        left_key == right_key or right_key in left_key or left_key in right_key
    )


def _model_aliases(model: str) -> Iterator[str]:
    yield model
    parts = [p.strip() for p in model.split("/")]
    parts = [p for p in parts if p != ""]
    if len(parts) <= 1:
        return
    dash = parts[0].rfind("-")
    prefix = parts[0][: dash + 1] if dash >= 0 else ""
    for part in parts:
        yield part
        if prefix and not part.lower().startswith(prefix.lower()):
            yield prefix + part


def _model_matches(material: str, requested_model: str) -> bool:
    material_key = normalize_key(material)
    if material_key == "":
        return False
    for alias in _model_aliases(requested_model):
        alias_key = normalize_key(alias)
        if alias_key != "" and (alias_key == material_key or alias_key in material_key or material_key in alias_key):
            return True
    return False


class _Context:
    """Report + groups with the lookups the catalog rows repeat (model keys, raw cells by period)."""

    def __init__(self, report: NgRateReport, groups: list[ModelGroupRecord]):
        self.report = report
        self.groups = groups
        self._keys: dict[str, list[str]] = {}
        self.raw_by_period: dict[str, list[tuple[tuple[str, str, str, str, str], tuple[float, float]]]] = {}
        for item in report.group_raw_in.items():
            self.raw_by_period.setdefault(item[0][4], []).append(item)

    def model_keys(self, model: str) -> list[str]:
        if model not in self._keys:
            self._keys[model] = _find_model_keys(model, self.report, self.groups)
        return self._keys[model]


def _find_model_keys(model: str, report: NgRateReport, groups: list[ModelGroupRecord]) -> list[str]:
    seen: set[str] = set()
    keys: list[str] = []
    for group in groups:
        for mid in group.mid_groups:
            if not _model_matches(mid.material, model):
                continue
            key = model_key(group.name, mid.material)
            if key not in seen:
                seen.add(key)
                keys.append(key)
    for key in report.group_summary:
        separator = key.find("::")
        material = key[separator + 2:] if separator >= 0 and separator + 2 < len(key) else key
        if _model_matches(material, model) and key not in seen:
            seen.add(key)
            keys.append(key)
    return keys


def _detail_month_ppm(row: CauseCatalogRow, period_key: str, ctx: _Context) -> float:
    if row.process.strip() == "" or row.ng_name.strip() == "":
        return 0.0
    report = ctx.report
    keys = set(ctx.model_keys(row.model))
    if not keys:
        return 0.0

    raw_sum = 0.0
    raw_count = 0
    for (pt, pn, ng, group, key), (i, n) in ctx.raw_by_period.get(period_key, ()):
        if (
            group not in keys
            or key != period_key
            or not _loose_match(pn, row.process)
            or not _loose_match(ng, row.ng_name)
            or (row.type.strip() != "" and not _loose_match(pt, row.type))
        ):
            continue
        ppm = float(round(n / i * 1_000_000)) if i > 0 else 0.0
        if ppm <= 0:
            continue
        raw_sum += ppm
        raw_count += 1
    if raw_count > 0:
        return raw_sum / raw_count

    total = 0.0
    count = 0
    for reason in report.reason_rows:
        if reason.is_total:
            continue
        if (
            not _loose_match(reason.process_name, row.process)
            or not _loose_match(reason.ng_name, row.ng_name)
            or (row.type.strip() != "" and not _loose_match(reason.process_type, row.type))
        ):
            continue
        for group in reason.groups:
            if group.group_name not in keys:
                continue
            value = group.ppm.get(period_key, 0.0)
            if value <= 0:
                continue
            total += value
            count += 1
    return 0.0 if count == 0 else total / count


def _subtotal_month_ppm(index: int, period_key: str, ctx: _Context) -> float:
    if index < 0 or index >= len(CATALOG):
        return 0.0
    model = CATALOG[index].model
    total = 0.0
    for i in range(index + 1, len(CATALOG)):
        child = CATALOG[i]
        if child.is_subtotal or child.model != model:
            break
        total += _detail_month_ppm(child, period_key, ctx)
    return total


def _model_month_ppm(model: str, period_key: str, ctx: _Context) -> float:
    total = 0.0
    count = 0
    for key in ctx.model_keys(model):
        value = 0.0
        for row in ctx.report.group_summary.get(key) or []:
            if row.is_total:
                value = row.ppm.get(period_key, 0.0)
                break
        if value <= 0:
            continue
        total += value
        count += 1
    return 0.0 if count == 0 else total / count


def _parse_share(share: str) -> float | None:
    text = (share or "").strip().rstrip("%").strip()
    cleaned = text.replace(",", "")
    if not _NUMBER.match(cleaned):
        return None
    value = float(cleaned)
    ratio = value / 100.0 if value > 1 else value
    return ratio if 0 <= ratio <= 1 and math.isfinite(ratio) else None


def _parent_subtotal_index(row_index: int) -> int:
    if row_index < 0 or row_index >= len(CATALOG):
        return -1
    model = CATALOG[row_index].model
    for index in range(row_index - 1, -1, -1):
        row = CATALOG[index]
        if row.model != model:
            break
        if row.is_subtotal:
            return index
    return -1


def calculate(groups: list[ModelGroupRecord], hier: HierReports) -> dict[str, Any]:
    """CauseMonthlyTabDto JSON; reads the Mid detail report (hier.by_mid) of the Daily stage."""
    report = hier.by_mid
    if report is None:
        raise RuntimeError("Daily model hierarchy is required for cause-monthly.")
    periods = [p for p in report_periods(report) if p["kind"] == "month"]
    ctx = _Context(report, groups)
    rows: list[dict[str, Any]] = []

    for index, seed in enumerate(CATALOG):
        ppm = {
            p["key"]: finite(
                _subtotal_month_ppm(index, p["key"], ctx)
                if seed.is_subtotal
                else _detail_month_ppm(seed, p["key"], ctx)
            )
            for p in periods
        }
        share = _parse_share(seed.share)
        parent_index = index if seed.is_subtotal else _parent_subtotal_index(index)
        weighted = {
            p["key"]: (
                finite(_subtotal_month_ppm(parent_index, p["key"], ctx) * share)
                if share is not None and share > 0 and parent_index >= 0
                else 0.0
            )
            for p in periods
        }
        rows.append({
            "rowId": f"cause::{index:03d}",
            "model": seed.model,
            "type": null_if_blank(seed.type),
            "process": null_if_blank(seed.process),
            "ngName": null_if_blank(seed.ng_name),
            "number": int(seed.number) if _INT.match(seed.number) else None,
            "cause": null_if_blank(seed.cause),
            "shareRatio": share,
            "isSubtotal": seed.is_subtotal,
            "ppmByPeriod": ppm,
            "weightedPpmByPeriod": weighted,
        })

    models: list[str] = []
    for row in CATALOG:
        if row.model.strip() != "" and row.model not in models:
            models.append(row.model)
    model_rows = [
        {
            "model": model,
            "ppmByPeriod": {p["key"]: finite(_model_month_ppm(model, p["key"], ctx)) for p in periods},
        }
        for model in models
    ]
    return {"periods": periods, "rows": rows, "modelMonthlyRows": model_rows}
