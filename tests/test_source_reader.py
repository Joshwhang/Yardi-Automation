from engine.source_reader import read_source_file
from tests.helpers import make_source_file


def test_reads_address_period_and_fee(tmp_path):
    path = tmp_path / "building_001.xlsx"
    make_source_file(path, "123 Main St", "2025-06", 2500)

    record = read_source_file(str(path))

    assert record.source_file == "building_001.xlsx"
    assert record.raw_address == "123 Main St"
    assert record.raw_period == "2025-06"
    assert record.raw_fee == 2500


def test_reads_blank_fee_as_none(tmp_path):
    path = tmp_path / "building_002.xlsx"
    make_source_file(path, "456 Elm Ave", "2025-06", None)

    record = read_source_file(str(path))

    assert record.raw_fee is None
