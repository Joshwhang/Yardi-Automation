from __future__ import annotations

import os
from dataclasses import dataclass

from openpyxl import load_workbook


@dataclass
class SourceRecord:
    source_file: str
    raw_address: object
    raw_period: object
    raw_fee: object


def read_source_file(path: str) -> SourceRecord:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    record = SourceRecord(
        source_file=os.path.basename(path),
        raw_address=ws["B1"].value,
        raw_period=ws["B2"].value,
        raw_fee=ws["B3"].value,
    )

    wb.close()
    return record
