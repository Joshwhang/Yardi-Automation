from __future__ import annotations

import argparse
import os
import sys

from engine.output_writer import write_review_log, write_yardi_import
from engine.pipeline import run_pipeline


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Consolidate monthly management fees for Yardi import."
    )
    parser.add_argument("--inbox", required=True, help="Folder of per-building source .xlsx files")
    parser.add_argument("--master", required=True, help="Path to the master building list .xlsx")
    parser.add_argument("--period", required=True, help="Period label for output filenames, e.g. 2025-06")
    parser.add_argument("--outdir", required=True, help="Folder to write output files into")
    args = parser.parse_args(argv)

    os.makedirs(args.outdir, exist_ok=True)

    import_rows, review_rows = run_pipeline(args.inbox, args.master)

    import_path = os.path.join(args.outdir, f"yardi_import_{args.period}.csv")
    review_path = os.path.join(args.outdir, f"review_log_{args.period}.csv")

    write_yardi_import(import_rows, import_path)
    write_review_log(review_rows, review_path)

    print(f"{len(import_rows)} buildings processed successfully.")
    print(f"{len(review_rows)} flagged for review.")

    return 0


if __name__ == "__main__":
    sys.exit(main())
