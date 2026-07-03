from __future__ import annotations

from openpyxl import load_workbook

from engine.normalize import normalize_address


def load_master_list(path: str) -> dict[str, str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    header = [
        str(cell.value).strip().lower() if cell.value else ""
        for cell in ws[1]
    ]
    address_col = header.index("address")
    code_col = header.index("building code")

    lookup: dict[str, str] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        address = row[address_col]
        code = row[code_col]
        if not address or not code:
            continue
        lookup[normalize_address(str(address))] = str(code).strip()

    wb.close()
    return lookup
