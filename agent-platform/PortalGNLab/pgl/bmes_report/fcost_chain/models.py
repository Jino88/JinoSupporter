"""Port of Services/FCostModels.cs (F-COST rows, period columns, report) and the core-parts records of
FCostCorePartsService.cs."""
from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class FCostRow:
    """One MES072400 (AI_TOOL_00001 view P) row. `cols` are COL0001..COL0014 of a day answer;
    `values` replaces them in a row summed over a report range (FCostRow.Values)."""

    zrow_no: int = 0
    faccotx: str = ""
    prdgrtx: str = ""
    veridtx: str = ""
    modnotx: str = ""
    assemtx: str = ""
    abchgtx: str = ""
    mcodetx: str = ""
    matnrtx: str = ""
    ztypetx: str = ""
    tsort: str = ""
    zsort: str = ""
    ztype: str = ""
    facco: str = ""
    werks: str = ""
    prdgr: str = ""
    modno: str = ""
    verid: str = ""
    abchg: str = ""
    cat01: str = ""
    matnr: str = ""
    assem: str = ""
    twsyn: str = ""
    zvalu: str = ""
    cols: list[float] = field(default_factory=lambda: [0.0] * 14)
    values: list[float] | None = None

    def get_col(self, index: int) -> float:
        if self.values:
            return self.values[index - 1] if 1 <= index <= len(self.values) else 0.0
        return self.cols[index - 1] if 1 <= index <= len(self.cols) else 0.0

    @property
    def join_key(self) -> str:
        return "" if not self.matnrtx or not self.modnotx else f"{self.matnrtx}_{self.modnotx}"

    @property
    def alt_join_key(self) -> str:
        return "" if not self.matnrtx or not self.veridtx else f"{self.matnrtx}_{self.veridtx}"


KIND_UNKNOWN = "Unknown"
KIND_DAY = "Day"
KIND_WEEK = "Week"
KIND_MONTH = "Month"


@dataclass
class FCostColumnMeta:
    index: int = 0
    code: str = ""
    header: str = ""
    pdate: str = ""

    @property
    def kind(self) -> str:
        if not self.code:
            return KIND_UNKNOWN
        if "-" in self.code:
            return KIND_WEEK
        # .NET Length counts UTF-16 code units.
        length = len(self.code.encode("utf-16-le")) // 2
        if length == 8:
            return KIND_DAY
        if length == 6:
            return KIND_MONTH
        return KIND_UNKNOWN


@dataclass
class FCostMaterialBlock:
    display_name: str = ""
    product_group: str = ""
    model_no: str = ""
    material: str = ""
    verid: str = ""
    input: FCostRow | None = None  # INAMT
    cost: FCostRow | None = None  # FCOST
    rate: FCostRow | None = None  # FRATE

    @property
    def input_total(self) -> float:
        if self.input is not None and self.input.values:
            return sum_doubles(self.input.values)
        return self.input.get_col(8) if self.input is not None else 0.0


@dataclass
class FCostSubGroupAggregate:
    display: str = ""
    group_name: str = ""
    mid_group_name: str = ""
    sub_group_key: str = ""
    matched_material_count: int = 0
    input_by_col: list[float] = field(default_factory=lambda: [0.0] * 14)
    cost_by_col: list[float] = field(default_factory=lambda: [0.0] * 14)
    source_rate_by_col: list[float] = field(default_factory=lambda: [0.0] * 14)

    @property
    def rate_by_col(self) -> list[float]:
        count = max(len(self.input_by_col), len(self.cost_by_col))
        result = []
        for i in range(count):
            inp = self.input_by_col[i] if i < len(self.input_by_col) else 0.0
            cost = self.cost_by_col[i] if i < len(self.cost_by_col) else 0.0
            result.append(cost / inp * 100.0 if inp > 0 else 0.0)
        return result


@dataclass
class FCostReport:
    total: FCostMaterialBlock | None = None
    materials: list[FCostMaterialBlock] = field(default_factory=list)
    sub_groups: list[FCostSubGroupAggregate] = field(default_factory=list)
    unmapped_materials: list[FCostMaterialBlock] = field(default_factory=list)
    columns: list[FCostColumnMeta] = field(default_factory=list)
    total_rows: int = 0


def sum_doubles(values: list[float]) -> float:
    """Enumerable.Sum over doubles: plain left-to-right addition starting from 0."""
    total = 0.0
    for value in values:
        total += value
    return total


# --- core parts (MES072410, view G) -------------------------------------------------------


@dataclass
class CorePartsRow:
    faccotx: str = ""
    cptyptx: str = ""
    ztypetx: str = ""
    ztote: str = ""
    cptyp: str = ""
    facco: str = ""
    ztype: str = ""
    cols: list[float | None] = field(default_factory=lambda: [None] * 14)

    def get_col(self, index: int) -> float | None:
        return self.cols[index - 1] if 1 <= index <= 14 else None


@dataclass
class CorePartsColumn:
    col_index: int
    code: str
    header: str
    pdate: str
    kind: str


@dataclass
class CorePartsParseResult:
    rows: list[CorePartsRow]
    columns: list[CorePartsColumn]
    column_count: int


@dataclass
class CorePartsKpiPeriod:
    col_index: int
    code: str
    header: str
    pdate: str
    kind: str
    total_cost_usd: float | None
    total_rate_percent: float | None


@dataclass
class CorePartsKpiSnapshot:
    query_date: object
    periods: list[CorePartsKpiPeriod]
