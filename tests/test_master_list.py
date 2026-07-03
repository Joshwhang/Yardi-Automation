from engine.master_list import load_master_list
from tests.helpers import make_master_list_file


def test_loads_address_to_code_mapping(tmp_path):
    path = tmp_path / "master.xlsx"
    make_master_list_file(
        path,
        [("123 Main St.", "JP-001"), ("456 Elm Ave", "JP-002")],
    )

    result = load_master_list(str(path))

    assert result == {"123 main st": "JP-001", "456 elm ave": "JP-002"}


def test_skips_rows_with_missing_address_or_code(tmp_path):
    path = tmp_path / "master.xlsx"
    make_master_list_file(
        path,
        [("123 Main St", "JP-001"), ("", "JP-002"), ("789 Oak Dr", "")],
    )

    result = load_master_list(str(path))

    assert result == {"123 main st": "JP-001"}
