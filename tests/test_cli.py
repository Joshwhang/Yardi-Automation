import csv
import os

from engine.cli import main
from tests.helpers import make_master_list_file, make_source_file


def test_end_to_end_run_produces_expected_output_files(tmp_path, capsys):
    inbox = tmp_path / "Inbox"
    inbox.mkdir()
    master_path = tmp_path / "master.xlsx"
    outdir = tmp_path / "Output"

    make_master_list_file(
        master_path, [("123 Main St", "JP-001"), ("456 Elm Ave", "JP-002")]
    )
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", 2500)
    make_source_file(inbox / "b2.xlsx", "999 Unknown Ave", "2025-06", 3000)

    exit_code = main(
        [
            "--inbox", str(inbox),
            "--master", str(master_path),
            "--period", "2025-06",
            "--outdir", str(outdir),
        ]
    )

    assert exit_code == 0

    import_path = outdir / "yardi_import_2025-06.csv"
    review_path = outdir / "review_log_2025-06.csv"
    assert import_path.exists()
    assert review_path.exists()

    with open(import_path, newline="") as f:
        import_rows = list(csv.reader(f))
    assert len(import_rows) == 2  # header + 1 matched row

    with open(review_path, newline="") as f:
        review_rows = list(csv.reader(f))
    assert len(review_rows) == 2  # header + 1 unmatched row

    captured = capsys.readouterr()
    assert "1 buildings processed successfully." in captured.out
    assert "1 flagged for review." in captured.out
