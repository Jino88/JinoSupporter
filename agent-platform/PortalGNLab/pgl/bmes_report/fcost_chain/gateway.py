"""AI_TOOL_00001 calls and answer parsing. Port of BmesGateway.MES072400.cs (view P), MES072410.cs (view G),
MES050027.cs (view V) and the parts of BmesToolRows.cs they use."""
from __future__ import annotations

import json
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from typing import Any

from pgl.tool_client import ToolClient, ToolResult, ToolResultSet

from .dotnet import (
    cell_text,
    digits_of,
    is_blank,
    parse_decimal,
    parse_double,
    parse_double_thousands,
    upper,
)
from .models import (
    CorePartsColumn,
    CorePartsParseResult,
    CorePartsRow,
    FCostColumnMeta,
    FCostRow,
)

TOOL_NAME = "AI_TOOL_00001"


def fcost_parameters(sdate: date) -> dict[str, Any]:
    """BmesGateway.FCostParameters (view P)."""
    return {"ZTYPE": "P", "SDATE": sdate.isoformat(), "ZGUBN": "D", "FACCO": "GN"}


def core_parts_parameters(query_date: date) -> dict[str, Any]:
    """BmesGateway.CorePartsParameters (view G)."""
    return {"ZTYPE": "G", "SDATE": query_date.isoformat(), "ZGUBN": "D", "FACCO": "GN"}


def raw_parameters(sdate: date, period_code: str, facility: str) -> dict[str, Any]:
    """BmesGateway.FcostRawParameters (view V)."""
    return {"ZTYPE": "V", "SDATE": sdate.isoformat(), "ZGUBN": period_code, "FACCO": facility}


def find_set(result: ToolResult, *columns: str) -> ToolResultSet | None:
    """BmesToolRows.FindSet: the set with all columns and the most rows (first one on a tie)."""
    matching = [s for s in result.result_sets if all(s.column(c) >= 0 for c in columns)]
    if not matching:
        return None
    return sorted(matching, key=lambda s: -len(s.rows))[0]


def _objects(result_set: ToolResultSet) -> list[dict[str, Any]]:
    """The "contents" objects BmesToolRows.ToSearchListJson wrote: one dict per row, exact column names."""
    objects = []
    for row in result_set.rows:
        item: dict[str, Any] = {}
        for i, name in enumerate(result_set.columns):
            if i >= len(row):
                break
            item[name] = row[i]
        objects.append(item)
    return objects


# --- view P --------------------------------------------------------------------------------


@dataclass
class FCostResponse:
    rows: list[FCostRow]
    columns: list[FCostColumnMeta]


def fcost_from_result(result: ToolResult) -> FCostResponse:
    """BmesGateway.FCostFromResult."""
    grid = find_set(result, "COL0001", "ZTYPE", "TSORT")
    if grid is None:
        return FCostResponse([], [])
    periods = find_set(result, "ZCOLN", "PDATE")
    rows = [_parse_fcost_row(item) for item in _objects(grid)]
    _forward_fill_fcost_triplets(rows)
    return FCostResponse(rows, _parse_fcost_column_meta(_objects(periods)) if periods is not None else [])


def _json_string(value: Any) -> str:
    """JsonElement.GetString() ?? "": null gives ""; a non-string element throws."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    kind = "Number" if isinstance(value, (int, float)) and not isinstance(value, bool) else (
        "True" if value is True else "False" if value is False else "Object"
    )
    raise ValueError(f"The requested operation requires an element of type 'String', but the target element has type '{kind}'.")


def _parse_fcost_column_meta(items: list[dict[str, Any]]) -> list[FCostColumnMeta]:
    result = []
    for item in items:
        code = _json_string(item["ZPVTT"]) if "ZPVTT" in item else ""
        header = _json_string(item["ZPVTT_TX"]) if "ZPVTT_TX" in item else ""
        pdate = _json_string(item["PDATE"]) if "PDATE" in item else ""
        col_name = _json_string(item["ZCOLN"]) if "ZCOLN" in item else ""
        index = 0
        if len(col_name) > 3:
            try:
                index = _int_parse(col_name[3:])
            except ValueError:
                index = 0
        if index < 1 or index > 14:
            continue
        result.append(FCostColumnMeta(index=index, code=code, header=header, pdate=pdate))
    result.sort(key=lambda c: c.index)
    return result


def _int_parse(text: str) -> int:
    """int.TryParse(text) with NumberStyles.Integer: optional surrounding white space and a leading sign."""
    stripped = text.strip()
    body = stripped[1:] if stripped[:1] in "+-" else stripped
    if not body or not body.isascii() or not body.isdigit():
        raise ValueError(text)
    return int(stripped)


def _parse_fcost_row(item: dict[str, Any]) -> FCostRow:
    def s(name: str) -> str:
        value = item.get(name)
        return "" if value is None else cell_text(value)

    def d(name: str) -> float:
        value = item.get(name)
        if value is None:
            return 0.0
        parsed = parse_double(value)
        return parsed if parsed is not None else 0.0

    return FCostRow(
        faccotx=s("FACCO_TX"), prdgrtx=s("PRDGR_TX"), veridtx=s("VERID_TX"),
        modnotx=s("MODNO_TX"), assemtx=s("ASSEM_TX"), abchgtx=s("ABCHG_TX"),
        mcodetx=s("MCODE_TX"), matnrtx=s("MATNR_TX"), ztypetx=s("ZTYPE_TX"),
        tsort=s("TSORT"), zsort=s("ZSORT"), ztype=s("ZTYPE"),
        facco=s("FACCO"), werks=s("WERKS"), prdgr=s("PRDGR"),
        modno=s("MODNO"), verid=s("VERID"), abchg=s("ABCHG"),
        cat01=s("CAT01"), matnr=s("MATNR"), assem=s("ASSEM"),
        twsyn=s("TWSYN"), zvalu=s("ZVALU"),
        cols=[d(f"COL{i:04d}") for i in range(1, 15)],
    )


_FILL_FIELDS = (
    "faccotx", "prdgrtx", "veridtx", "modnotx", "assemtx", "abchgtx", "mcodetx", "matnrtx",
    "facco", "werks", "prdgr", "modno", "verid", "abchg", "cat01", "matnr", "assem", "twsyn",
)


def _forward_fill_fcost_triplets(rows: list[FCostRow]) -> None:
    anchor: FCostRow | None = None
    for row in rows:
        if upper(row.ztype) == "INAMT":
            anchor = row
            continue
        if anchor is None:
            continue
        for name in _FILL_FIELDS:
            if not getattr(row, name):
                setattr(row, name, getattr(anchor, name))


# --- view G --------------------------------------------------------------------------------


def core_parts_from_result(result: ToolResult) -> CorePartsParseResult:
    """BmesGateway.CorePartsFromResult."""
    grid = find_set(result, "CPTYP_TX", "COL0001", "ZTYPE")
    if grid is None:
        return CorePartsParseResult([], [], 0)
    periods = find_set(result, "ZCOLN", "PDATE")
    return _parse_core_parts(_objects(grid), _objects(periods) if periods is not None else None)


def _prop(item: Any, name: str) -> tuple[bool, Any]:
    """CorePartsProp: exact name first, then case-insensitive."""
    if not isinstance(item, dict):
        return False, None
    if name in item:
        return True, item[name]
    for key, value in item.items():
        if key.lower() == name.lower() or upper(key) == upper(name):
            return True, value
    return False, None


def _text(item: Any, name: str) -> str:
    found, value = _prop(item, name)
    if not found or value is None:
        return ""
    if isinstance(value, str):
        return value
    return json.dumps(value, ensure_ascii=False)  # GetRawText


def _number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text:
        return None
    return parse_double_thousands(text)


def _parse_core_parts(contents: list[dict[str, Any]], metadata: list[dict[str, Any]] | None) -> CorePartsParseResult:
    rows: list[CorePartsRow] = []
    column_count = 0
    for item in contents:
        row = CorePartsRow(
            faccotx=_text(item, "FACCO_TX"),
            cptyptx=_text(item, "CPTYP_TX"),
            ztypetx=_text(item, "ZTYPE_TX"),
            ztote=_text(item, "ZTOTE"),
            cptyp=_text(item, "CPTYP"),
            facco=_text(item, "FACCO"),
            ztype=_text(item, "ZTYPE"),
        )
        for index in range(1, 15):
            found, value = _prop(item, f"COL{index:04d}")
            if found:
                column_count = max(column_count, index)
                row.cols[index - 1] = _number(value)
        rows.append(row)

    _forward_fill_core_triplets(rows)
    columns = _parse_trusted_column_metadata(metadata)
    if columns:
        column_count = max(column_count, max(c.col_index for c in columns))
    return CorePartsParseResult(rows, columns, column_count)


def _forward_fill_core_triplets(rows: list[CorePartsRow]) -> None:
    anchor: CorePartsRow | None = None
    for row in rows:
        if upper(row.ztype) == "INAMT":
            anchor = row
            continue
        continuation = upper(row.ztype) in ("FCOST", "FRATE")
        if not continuation:
            anchor = None
            continue
        if anchor is None:
            continue
        if is_blank(row.faccotx):
            row.faccotx = anchor.faccotx
        if is_blank(row.cptyptx):
            row.cptyptx = anchor.cptyptx
        if is_blank(row.facco):
            row.facco = anchor.facco
        if is_blank(row.cptyp):
            row.cptyp = anchor.cptyp


def _parse_trusted_column_metadata(items: list[dict[str, Any]] | None) -> list[CorePartsColumn]:
    result: list[CorePartsColumn] = []
    for item in items or []:
        digits = digits_of(_text(item, "ZCOLN"))
        index = int(digits) if digits and digits.isascii() else 0
        if index < 1 or index > 14:
            continue
        code = _text(item, "ZPVTT")
        header = _text(item, "ZPVTT_TX")
        pdate = _text(item, "PDATE")
        if is_blank(code) and is_blank(header) and is_blank(pdate):
            continue
        result.append(CorePartsColumn(index, code, header, pdate, _infer_period_kind(code, pdate)))
    first: dict[int, CorePartsColumn] = {}
    for column in result:
        first.setdefault(column.col_index, column)
    return sorted(first.values(), key=lambda c: c.col_index)


def _infer_period_kind(code: str, pdate: str) -> str:
    candidate = pdate if is_blank(code) else code
    if "-" in candidate:
        return "Week"
    digits = digits_of(candidate)
    return {8: "Day", 6: "Month"}.get(len(digits), "Unknown")


# --- view V --------------------------------------------------------------------------------


@dataclass
class RawSourceRow:
    """BmesFcostRawSourceRow: amounts are SAP amount x 100 in VND."""

    facility: str
    plant: str
    line: str
    product_code: str
    product_name: str
    material_code: str
    material_name: str
    period_key: str
    standard_vnd: Decimal
    actual_vnd: Decimal


class _CIDict(dict):
    """Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)."""

    def __setitem__(self, key: str, value: str) -> None:
        super().__setitem__(upper(key), value)

    def __getitem__(self, key: str) -> str:
        return super().__getitem__(upper(key))

    def get(self, key: str, default: Any = None) -> Any:
        return super().get(upper(key), default)


def _row_dictionaries(result_set: ToolResultSet) -> list[_CIDict]:
    rows = []
    for source in result_set.rows:
        row = _CIDict()
        for i, name in enumerate(result_set.columns):
            if i >= len(source):
                break
            row[name] = cell_text(source[i])
        rows.append(row)
    return rows


def raw_rows_from_result(result: ToolResult) -> list[RawSourceRow]:
    """BmesGateway.FcostRawRowsFromResult."""
    data = find_set(result, "MATNR", "ASSEM", "ZPVTT", "INAMT", "FCAMT")
    if data is None:
        return []
    product_names: dict[str, str] = {}
    material_names: dict[str, str] = {}
    names = find_set(result, "Product Code", "Product Name", "Material Code", "Material Name")
    if names is not None:
        for row in _row_dictionaries(names):
            product_names.setdefault(upper(row["Product Code"].strip()), row["Product Name"].strip())
            material_names.setdefault(upper(row["Material Code"].strip()), row["Material Name"].strip())

    rows = []
    for row in _row_dictionaries(data):
        product = row["MATNR"].strip()
        material = row["ASSEM"].strip()
        rows.append(RawSourceRow(
            facility=row.get("FACCO", "").strip(),
            plant=row.get("WERKS", "").strip(),
            line=row.get("VERID", "").strip(),
            product_code=product,
            product_name=product_names.get(upper(product), ""),
            material_code=material,
            material_name=material_names.get(upper(material), ""),
            period_key=row["ZPVTT"].strip(),
            standard_vnd=parse_decimal(row["INAMT"]),
            actual_vnd=parse_decimal(row["FCAMT"]),
        ))
    return rows


def fetch_fcost(client: ToolClient, sdate: date) -> FCostResponse:
    return fcost_from_result(client.execute(TOOL_NAME, fcost_parameters(sdate)))


def fetch_core_parts(client: ToolClient, query_date: date) -> CorePartsParseResult:
    return core_parts_from_result(client.execute(TOOL_NAME, core_parts_parameters(query_date)))


def fetch_raw_rows(client: ToolClient, sdate: date, period_code: str, facility: str) -> list[RawSourceRow]:
    return raw_rows_from_result(client.execute(TOOL_NAME, raw_parameters(sdate, period_code, facility)))
