# Yardi Management Fee Import Automation — Design

## Background

During a summer internship in the accounting department at Jamison Properties
(Koreatown, LA), management fees for 40+ properties were manually transcribed
each month: reading the fee off a per-building Excel source file, looking up
the building's Yardi Voyager building code from a master address list, and
assembling a consolidated monthly sheet that was then uploaded via Yardi
Voyager's import feature. This was repeated for every month of 2024 and 2025
(24 monthly sheets).

This project builds a prototype to **pitch to the Jamison accounting team**:
a working demo of an automated replacement for that manual process. Since the
internship has ended, real Jamison data and systems are not available — the
demo uses realistic, recreated sample data (no real financial or tenant
information).

## Goals

- Eliminate manual re-keying of management fees and building codes into a
  monthly master sheet.
- Produce a file ready to hand to Yardi Voyager's import feature.
- Never silently drop or misreport a value — anything uncertain is flagged
  for human review rather than guessed at.
- Deliver something a non-technical accounting staffer can run with one click.

## Non-goals

- Confirming the exact Yardi Voyager import column spec (GL accounts, date
  formats, etc.) — the real spec isn't available outside Jamison's systems.
  The demo uses a clearly-labeled placeholder format and flags this as a
  "verify before production use" item in the pitch materials.
- Automating anything beyond the management fee consolidation step (e.g., not
  touching other Voyager workflows).
- Building a multi-user or scheduled/server-based system — this is a
  single-user, run-on-demand tool.

## Architecture

```
[Inbox folder]                [Master Building List]
  building_001.xlsx                (address -> building code)
  building_002.xlsx        \       |
  ...                       \      |
  building_04X.xlsx          v     v
                        +-------------------+
                        |  Python engine     |
                        |  (parse, match,    |
                        |   validate)        |
                        +-------------------+
                           |            |
                           v            v
                  [Yardi import file]  [Review log]
                   (clean, matched)     (unmatched / bad rows)
                           ^
                           |
                   +-------------------+
                   | Control workbook  |
                   | (.xlsm, "Run"     |
                   |  button, VBA)     |
                   +-------------------+
```

- **Control workbook (`.xlsm`)**: contains a "Run Monthly Import" button. The
  attached VBA macro prompts for (or reads from a settings sheet) the period
  being processed, then shells out to the Python engine, passing the inbox
  folder path, master list path, and period.
- **Python engine**: does all real logic — reading source files, normalizing
  and matching addresses, validating fee values, writing the Yardi import
  file and the review log. Built test-first with a fixture-based test suite.
- **VBA's job is thin**: kick off the Python process, wait for it to finish,
  read back a short result summary (counts processed/flagged), and show it
  to the user in a message box / status sheet. No business logic lives in
  VBA.

This split exists because VBA can't be run or tested by Claude Code in this
environment — putting the real logic in Python means it can be built with
proper automated tests and verified working before the pitch, while VBA is
kept to the minimum surface needed for the "click a button in Excel" feel.

## Data handling & validation

For each source file in the inbox:

1. Extract building address, management fee amount, and period from the
   file's known template layout (fixed cell locations).
2. Normalize the address (trim whitespace, collapse spacing, case-fold) and
   look it up against the master list.
   - **Match found** → row goes into the clean Yardi import output with the
     resolved building code.
   - **No match** → row goes into the review log with the raw address and
     source filename, *not* into the clean output.
3. Validate the fee amount: must be present and a positive number.
   - Blank, non-numeric, zero, or negative → flagged in the review log.
4. Detect duplicates: if the same resolved building code appears more than
   once in a single run, all instances for that building are flagged in the
   review log (not auto-merged or silently deduplicated).

Output artifacts per run:
- `yardi_import_<period>.csv` — clean, matched, valid rows only, in the
  placeholder Yardi import format.
- `review_log_<period>.csv` — everything that needs a human to look at it,
  with a reason column (`unmatched_address`, `invalid_fee`, `duplicate`).

## Testing

The Python engine is built test-first (TDD) with fixtures covering:
- A normal, fully-matched building.
- An address with extra whitespace / minor formatting difference from the
  master list (should still match after normalization).
- A missing/blank fee value.
- A non-numeric fee value.
- A duplicate building code within one run.
- An address with no match in the master list at all.

## Pitch deliverables

- Recreated sample data: a master building list and a batch of ~40 sample
  per-building source files (realistic structure, fabricated numbers).
- Python engine source + automated test suite.
- `.xlsm` control workbook with the run button.
- Short README: what it does, how to set it up (Python install, folder
  locations), and the explicit "confirm real Yardi import column spec before
  production use" caveat.
- Sample generated output (clean import file + review log) to show what
  "done" looks like end to end.
