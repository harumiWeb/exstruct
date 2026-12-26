from exstruct.io import dict_without_empty_values
from exstruct.models import CellMetadata, CellRow


def test_dict_without_empty_values_nested() -> None:
    data = {
        "a": 1,
        "b": "",
        "c": [],
        "d": {},
        "e": None,
        "f": {"x": "ok", "y": "", "z": {"k": None, "m": 2}},
        "g": [1, "", {}, []],
    }
    filtered = dict_without_empty_values(data)
    assert filtered == {"a": 1, "f": {"x": "ok", "z": {"m": 2}}, "g": [1]}


def test_dict_without_empty_values_keeps_typed_empty_cell_only() -> None:
    row = CellRow(
        r=1,
        c={"0": "", "1": ""},
        cell_metadata={"0": CellMetadata(kind="text")},
    )

    assert dict_without_empty_values(row) == {
        "r": 1,
        "c": {"0": ""},
        "cell_metadata": {"0": {"kind": "text"}},
    }
