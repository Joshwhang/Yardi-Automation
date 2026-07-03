# Control Workbook Setup

This turns `engine/cli.py` into a one-click button inside Excel.

## One-time setup

1. Make sure Python 3.9+ is installed and `python` is on your PATH, and that
   `pip install -r requirements.txt` has been run (installs `openpyxl`).
2. Create a new macro-enabled workbook and save it as
   `control_workbook/Yardi_Fee_Import.xlsm`.
3. Open the VBA editor (Alt+F11), right-click the project, choose
   "Import File...", and import `ImportMacro.bas`.
4. On a worksheet, insert a button (Developer tab > Insert > Button) and
   assign it to the `RunMonthlyImport` macro.
5. Save the workbook.

## Folder layout expected next to the workbook

```
Yardi_Fee_Import.xlsm
master_building_list.xlsx
engine/            (the Python package directory)
requirements.txt
Inbox/
  building_001.xlsx
  building_002.xlsx
  ...
Output/            (created automatically)
```

For the demo, copy `sample_data/output/master_building_list.xlsx` and the
contents of `sample_data/output/Inbox/` into this layout.

## Manual verification steps (requires Excel)

1. Click the button.
2. Enter a period, e.g. `2025-06`.
3. Confirm a summary message box appears with counts matching the CLI run
   from Task 9 Step 3 (42 processed, 5 flagged).
4. Confirm `Output/yardi_import_2025-06.csv` and
   `Output/review_log_2025-06.csv` were created.
