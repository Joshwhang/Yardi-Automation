import csv

from engine.output_writer import write_review_log, write_yardi_import
from engine.pipeline import ImportRow, ReviewRow


def test_writes_yardi_import_csv(tmp_path):
    path = tmp_path / "yardi_import.csv"
    rows = [ImportRow(building_code="JP-001", period="2025-06", fee=2500.5)]

    write_yardi_import(rows, str(path))

    with open(path, newline="") as f:
        reader = list(csv.reader(f))

    assert reader[0] == ["BuildingCode", "Period", "ManagementFee"]
    assert reader[1] == ["JP-001", "2025-06", "2500.50"]


def test_writes_review_log_csv(tmp_path):
    path = tmp_path / "review_log.csv"
    rows = [
        ReviewRow(
            source_file="b1.xlsx",
            raw_address="999 Unknown Ave",
            raw_fee="2500",
            reason="unmatched_address",
        )
    ]

    write_review_log(rows, str(path))

    with open(path, newline="") as f:
        reader = list(csv.reader(f))

    assert reader[0] == ["SourceFile", "RawAddress", "RawFee", "Reason"]
    assert reader[1] == ["b1.xlsx", "999 Unknown Ave", "2500", "unmatched_address"]
