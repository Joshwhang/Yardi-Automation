from engine.pipeline import run_pipeline
from tests.helpers import make_master_list_file, make_source_file


def _setup(tmp_path):
    inbox = tmp_path / "Inbox"
    inbox.mkdir()
    master_path = tmp_path / "master.xlsx"
    return inbox, master_path


def test_matched_valid_building_goes_to_import_rows(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", 2500)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert len(import_rows) == 1
    assert import_rows[0].building_code == "JP-001"
    assert import_rows[0].period == "2025-06"
    assert import_rows[0].fee == 2500.0
    assert review_rows == []


def test_unmatched_address_goes_to_review_rows(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "999 Unknown Ave", "2025-06", 2500)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert import_rows == []
    assert len(review_rows) == 1
    assert review_rows[0].reason == "unmatched_address"
    assert review_rows[0].source_file == "b1.xlsx"


def test_invalid_fee_on_matched_building_goes_to_review_rows(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", None)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert import_rows == []
    assert len(review_rows) == 1
    assert review_rows[0].reason == "invalid_fee"


def test_duplicate_building_flags_both_instances(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", 2500)
    make_source_file(inbox / "b2.xlsx", "123 Main St", "2025-06", 2600)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert import_rows == []
    assert len(review_rows) == 2
    assert all(row.reason == "duplicate" for row in review_rows)
