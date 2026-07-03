from __future__ import annotations

import csv

from engine.pipeline import ImportRow, ReviewRow


def write_yardi_import(rows: list[ImportRow], path: str) -> None:
    with open(path, "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["BuildingCode", "Period", "ManagementFee"])
        for row in rows:
            writer.writerow([row.building_code, row.period, f"{row.fee:.2f}"])


def write_review_log(rows: list[ReviewRow], path: str) -> None:
    with open(path, "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["SourceFile", "RawAddress", "RawFee", "Reason"])
        for row in rows:
            writer.writerow([row.source_file, row.raw_address, row.raw_fee, row.reason])
