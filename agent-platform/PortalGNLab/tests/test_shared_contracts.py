import pytest

from pgl.models import model_group_from_json, model_group_to_json
from pgl.tool_client import FixtureToolClient, ToolError


def test_model_group_json_round_trip_and_flattening():
    data = {
        "id": 7,
        "name": "SPK A",
        "productGroup": "SPK",
        "sortOrder": 2,
        "midGroups": [
            {
                "material": "MAT-1",
                "subGroups": [
                    {"name": "", "lineShifts": ["L1-A"], "subGroups": [{"name": "n", "lineShifts": ["L2-B"], "subGroups": []}]},
                    {"name": "x", "lineShifts": ["L3-C"], "subGroups": []},
                ],
            }
        ],
    }
    group = model_group_from_json(data)
    assert group.mid_groups[0].line_shifts == ["L1-A", "L2-B", "L3-C"]
    assert model_group_to_json(group) == data


def test_fixture_client_matches_parameters_and_applies_result_rules():
    client = FixtureToolClient({
        "AI_TOOL_X": [
            ({"VIEW": "S"}, {"result": "S", "message": "", "resultSets": [{"columns": ["A", "B"], "rows": [[1, 2]]}]}),
            ({"VIEW": "E"}, {"result": "E", "message": "IVDT_M_018 no result", "resultSets": []}),
            ({"VIEW": "B"}, {"result": "B", "message": "bad", "resultSets": []}),
        ]
    })
    ok = client.execute("AI_TOOL_X", {"VIEW": "S"})
    assert ok.result_sets[0].records() == [{"A": 1, "B": 2}]
    assert ok.result_sets[0].column("b") == 1
    assert client.execute("AI_TOOL_X", {"VIEW": "E"}).is_empty
    with pytest.raises(ToolError) as bad:
        client.execute("AI_TOOL_X", {"VIEW": "B"})
    assert bad.value.code == "BAD_PARAMETER"
    with pytest.raises(ToolError):
        client.execute("AI_TOOL_X", {"VIEW": "Z"})
    assert [c[1]["VIEW"] for c in client.calls] == ["S", "E", "B", "Z"]
