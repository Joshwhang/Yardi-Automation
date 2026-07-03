# Yardi Management Fee Import Automation (Prototype)

A prototype that automates the manual monthly process of consolidating
per-building management fees into a file ready for Yardi Voyager's import
feature. Built to pitch to Jamison Properties' accounting team as a
replacement for manually re-keying ~45 buildings x 24 months of fee data.

**Status:** demo/prototype, built with recreated sample data — no real
Jamison Properties data is used anywhere in this repo.

## How it works

1. Each month, per-building source `.xlsx` files land in an `Inbox/` folder.
2. Click "Run Monthly Import" in the Excel control workbook
   (`control_workbook/`).
3. The workbook shells out to `engine/cli.py`, which:
   - looks up each building's Yardi code from `master_building_list.xlsx`
   - validates each fee amount
   - flags anything unmatched, invalid, or duplicated for manual review
   - writes `Output/yardi_import_<period>.csv` (clean, ready to import) and
     `Output/review_log_<period>.csv` (anything needing a human)
   Note: the Period column in the output reflects each source file's own period value; the `--period` argument is used only to name the output files.
4. A summary popup reports how many buildings were processed cleanly vs.
   flagged.

## Important caveat

The `yardi_import_<period>.csv` column layout
(`BuildingCode,Period,ManagementFee`) is a **placeholder** built without
access to Jamison's actual Yardi Voyager environment. Before this is used
for a real import, confirm the exact column layout, date format, and any
required fields (e.g. GL account) against Voyager's own import
documentation or with a Voyager admin.

## Setup

```bash
pip install -r requirements.txt
pytest                 # run the automated test suite
python sample_data/generate_sample_data.py   # regenerate the demo dataset
```

(If `python` or `pytest` aren't on your PATH, use `python3` and `python3 -m pytest` instead.)

See `control_workbook/README.md` for wiring up the Excel button.

## Project layout

- `engine/` — the Python logic (parsing, matching, validating, output)
- `tests/` — automated tests for everything in `engine/`
- `sample_data/` — recreated demo dataset generator + generated output
- `control_workbook/` — the Excel `.xlsm` macro and setup instructions
