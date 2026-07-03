from __future__ import annotations

import glob
import os
from dataclasses import dataclass

from engine.master_list import load_master_list
from engine.matcher import match_building
from engine.source_reader import read_source_file
from engine.validate import validate_fee


@dataclass
class ImportRow:
    building_code: str
    period: str
    fee: float


@dataclass
class ReviewRow:
    source_file: str
    raw_address: str
    raw_fee: str
    reason: str


def run_pipeline(
    inbox_dir: str, master_list_path: str
) -> tuple[list[ImportRow], list[ReviewRow]]:
    master_list = load_master_list(master_list_path)

    candidates = []
    for path in sorted(glob.glob(os.path.join(inbox_dir, "*.xlsx"))):
        record = read_source_file(path)
        building_code = match_building(record.raw_address, master_list)
        is_valid, fee_value = validate_fee(record.raw_fee)

        if building_code is None:
            reason = "unmatched_address"
        elif not is_valid:
            reason = "invalid_fee"
        else:
            reason = None

        candidates.append(
            {
                "record": record,
                "building_code": building_code,
                "fee_value": fee_value,
                "reason": reason,
            }
        )

    counts: dict[str, int] = {}
    for c in candidates:
        if c["reason"] is None:
            counts[c["building_code"]] = counts.get(c["building_code"], 0) + 1

    for c in candidates:
        if c["reason"] is None and counts[c["building_code"]] > 1:
            c["reason"] = "duplicate"

    import_rows: list[ImportRow] = []
    review_rows: list[ReviewRow] = []
    for c in candidates:
        record = c["record"]
        if c["reason"] is None:
            import_rows.append(
                ImportRow(
                    building_code=c["building_code"],
                    period=str(record.raw_period) if record.raw_period is not None else "",
                    fee=c["fee_value"],
                )
            )
        else:
            review_rows.append(
                ReviewRow(
                    source_file=record.source_file,
                    raw_address=str(record.raw_address) if record.raw_address is not None else "",
                    raw_fee=str(record.raw_fee) if record.raw_fee is not None else "",
                    reason=c["reason"],
                )
            )

    return import_rows, review_rows
