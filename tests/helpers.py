from openpyxl import Workbook


def make_master_list_file(path, entries):
    wb = Workbook()
    ws = wb.active
    ws.append(["Address", "Building Code"])
    for address, code in entries:
        ws.append([address, code])
    wb.save(path)


def make_source_file(path, address, period, fee):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "Building Address"
    ws["B1"] = address
    ws["A2"] = "Period"
    ws["B2"] = period
    ws["A3"] = "Management Fee"
    ws["B3"] = fee
    wb.save(path)
