# Yardi Management Fee Import Automation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a demo-ready prototype that consolidates per-building management fee source files into a single Yardi-Voyager-import-ready file, triggered by one button in an Excel control workbook, for pitching to Jamison Properties' accounting team.

**Architecture:** A thin VBA macro in a control `.xlsm` workbook shells out to a Python engine. The Python engine reads a master address→building-code list and every per-building source `.xlsx` file in an Inbox folder, normalizes and matches addresses, validates fee values, detects duplicates, and writes two CSVs: a clean Yardi import file and a review log of anything that needs a human. VBA reads back row counts and shows a summary message box.

**Tech Stack:** Python 3.9+, openpyxl (reading/writing `.xlsx`), pytest (testing), VBA (thin orchestration layer only, not independently testable in this environment).

## Global Constraints

- Python 3.9+ is the target runtime. Any function using the `X | None` union-type syntax must add `from __future__ import annotations` at the top of that module (PEP 604 syntax isn't valid at runtime before 3.10 without this).
- Only two third-party dependencies allowed: `openpyxl` and `pytest` (per the spec's YAGNI goal — no extra frameworks).
- Every source file processed must end up in exactly one place: the clean Yardi import CSV, or the review log CSV. Never silently dropped. (Spec: "Data handling & validation".)
- Monetary values in the clean Yardi import CSV are formatted to exactly 2 decimal places.
- The Yardi import CSV column layout (`BuildingCode,Period,ManagementFee`) is an explicitly-labeled placeholder pending confirmation against real Yardi Voyager import documentation — this must be called out in the top-level README (spec's "Non-goals").
- No real Jamison Properties financial data anywhere in this repo — all sample data is fabricated (spec: "Pitch deliverables").

---

## File Structure

```
engine/
  __init__.py
  normalize.py       # address normalization
  master_list.py     # load address -> building code lookup
  validate.py        # fee value validation
  matcher.py         # match a raw address against the master list
  source_reader.py   # read one per-building source .xlsx
  pipeline.py         # orchestrate: read inbox, match, validate, dedupe
  output_writer.py   # write the two output CSVs
  cli.py             # command-line entry point used by the VBA macro
tests/
  helpers.py          # shared fixture builders (write sample .xlsx files)
  test_normalize.py
  test_master_list.py
  test_validate.py
  test_matcher.py
  test_source_reader.py
  test_pipeline.py
  test_output_writer.py
  test_cli.py
sample_data/
  generate_sample_data.py
  output/             # generated demo dataset (committed, for the pitch)
control_workbook/
  ImportMacro.bas
  README.md
requirements.txt
pytest.ini
README.md
```

Each `engine/` module has one job: normalize a string, load a lookup table, validate a value, match one thing against a lookup, read one file, orchestrate the above, or write output. `pipeline.py` is the only module that imports the others — everything else is independently testable in isolation.

---

## Task 1: Project scaffolding + address normalization

**Files:**
- Create: `requirements.txt`
- Create: `pytest.ini`
- Create: `engine/__init__.py`
- Create: `engine/normalize.py`
- Test: `tests/test_normalize.py`

**Interfaces:**
- Produces: `normalize_address(address: str | None) -> str` — used by `matcher.py` and `master_list.py` in later tasks.

- [ ] **Step 1: Create scaffolding files**

`requirements.txt`:
```
openpyxl>=3.1
pytest>=7.0
```

`pytest.ini`:
```ini
[pytest]
pythonpath = .
```

`engine/__init__.py`: empty file.

- [ ] **Step 2: Write the failing test**

`tests/test_normalize.py`:
```python
from engine.normalize import normalize_address


def test_normalizes_case_and_whitespace():
    assert normalize_address("  123  Main   St  ") == "123 main st"


def test_treats_punctuation_as_insignificant():
    assert normalize_address("123 Main St.") == normalize_address("123 Main St")


def test_handles_none():
    assert normalize_address(None) == ""


def test_handles_empty_string():
    assert normalize_address("") == ""
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_normalize.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.normalize'`

- [ ] **Step 3: Write minimal implementation**

`engine/normalize.py`:
```python
import re


def normalize_address(address):
    if not address:
        return ""
    no_punct = re.sub(r"[.,]", "", address)
    collapsed = re.sub(r"\s+", " ", no_punct.strip())
    return collapsed.casefold()
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_normalize.py -v`
Expected: 4 passed

- [ ] **Step 5: Commit**

```bash
git add requirements.txt pytest.ini engine/__init__.py engine/normalize.py tests/test_normalize.py
git commit -m "Add address normalization"
```

---

## Task 2: Test fixture helpers + master list loader

**Files:**
- Create: `tests/helpers.py`
- Create: `engine/master_list.py`
- Test: `tests/test_master_list.py`

**Interfaces:**
- Consumes: `normalize_address(address) -> str` from Task 1.
- Produces: `load_master_list(path: str) -> dict[str, str]` (normalized address → building code) — used by `matcher.py` (Task 4) and `pipeline.py` (Task 6).
- Produces test helpers: `make_master_list_file(path, entries: list[tuple[str, str]])` and `make_source_file(path, address, period, fee)` — used by every later test that needs a real `.xlsx` fixture.

- [ ] **Step 1: Write the shared test helpers**

`tests/helpers.py`:
```python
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
```

- [ ] **Step 2: Write the failing test**

`tests/test_master_list.py`:
```python
from engine.master_list import load_master_list
from tests.helpers import make_master_list_file


def test_loads_address_to_code_mapping(tmp_path):
    path = tmp_path / "master.xlsx"
    make_master_list_file(
        path,
        [("123 Main St.", "JP-001"), ("456 Elm Ave", "JP-002")],
    )

    result = load_master_list(str(path))

    assert result == {"123 main st": "JP-001", "456 elm ave": "JP-002"}


def test_skips_rows_with_missing_address_or_code(tmp_path):
    path = tmp_path / "master.xlsx"
    make_master_list_file(
        path,
        [("123 Main St", "JP-001"), ("", "JP-002"), ("789 Oak Dr", "")],
    )

    result = load_master_list(str(path))

    assert result == {"123 main st": "JP-001"}
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_master_list.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.master_list'`

- [ ] **Step 3: Write minimal implementation**

`engine/master_list.py`:
```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_master_list.py -v`
Expected: 2 passed

- [ ] **Step 5: Commit**

```bash
git add tests/helpers.py engine/master_list.py tests/test_master_list.py
git commit -m "Add master building list loader"
```

---

## Task 3: Fee validation

**Files:**
- Create: `engine/validate.py`
- Test: `tests/test_validate.py`

**Interfaces:**
- Produces: `validate_fee(raw_fee: object) -> tuple[bool, float | None]` — used by `pipeline.py` (Task 6).

- [ ] **Step 1: Write the failing test**

`tests/test_validate.py`:
```python
from engine.validate import validate_fee


def test_accepts_positive_number():
    assert validate_fee(2500) == (True, 2500.0)


def test_accepts_formatted_currency_string():
    assert validate_fee("$2,500.00") == (True, 2500.0)


def test_rejects_none():
    assert validate_fee(None) == (False, None)


def test_rejects_zero():
    assert validate_fee(0) == (False, None)


def test_rejects_negative():
    assert validate_fee(-100) == (False, None)


def test_rejects_non_numeric_text():
    assert validate_fee("not a number") == (False, None)


def test_rejects_empty_string():
    assert validate_fee("") == (False, None)
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_validate.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.validate'`

- [ ] **Step 3: Write minimal implementation**

`engine/validate.py`:
```python
from __future__ import annotations


def validate_fee(raw_fee: object) -> tuple[bool, float | None]:
    if raw_fee is None or isinstance(raw_fee, bool):
        return False, None

    if isinstance(raw_fee, (int, float)):
        value = float(raw_fee)
    elif isinstance(raw_fee, str):
        cleaned = raw_fee.strip().replace("$", "").replace(",", "")
        try:
            value = float(cleaned)
        except ValueError:
            return False, None
    else:
        return False, None

    if value <= 0:
        return False, None
    return True, value
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_validate.py -v`
Expected: 7 passed

- [ ] **Step 5: Commit**

```bash
git add engine/validate.py tests/test_validate.py
git commit -m "Add management fee validation"
```

---

## Task 4: Address matcher

**Files:**
- Create: `engine/matcher.py`
- Test: `tests/test_matcher.py`

**Interfaces:**
- Consumes: `normalize_address(address) -> str` from Task 1.
- Produces: `match_building(raw_address: object, master_list: dict[str, str]) -> str | None` — used by `pipeline.py` (Task 6).

- [ ] **Step 1: Write the failing test**

`tests/test_matcher.py`:
```python
from engine.matcher import match_building

MASTER_LIST = {"123 main st": "JP-001", "456 elm ave": "JP-002"}


def test_matches_despite_formatting_differences():
    assert match_building("123 Main St.", MASTER_LIST) == "JP-001"


def test_returns_none_when_not_in_master_list():
    assert match_building("999 Unknown Ave", MASTER_LIST) is None


def test_returns_none_for_missing_address():
    assert match_building(None, MASTER_LIST) is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_matcher.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.matcher'`

- [ ] **Step 3: Write minimal implementation**

`engine/matcher.py`:
```python
from __future__ import annotations

from engine.normalize import normalize_address


def match_building(raw_address: object, master_list: dict[str, str]) -> str | None:
    if not raw_address:
        return None
    return master_list.get(normalize_address(str(raw_address)))
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_matcher.py -v`
Expected: 3 passed

- [ ] **Step 5: Commit**

```bash
git add engine/matcher.py tests/test_matcher.py
git commit -m "Add address-to-building-code matcher"
```

---

## Task 5: Source file reader

**Files:**
- Create: `engine/source_reader.py`
- Test: `tests/test_source_reader.py`

**Interfaces:**
- Consumes: `make_source_file(path, address, period, fee)` test helper from Task 2.
- Produces: `SourceRecord` dataclass (fields: `source_file: str`, `raw_address: object`, `raw_period: object`, `raw_fee: object`) and `read_source_file(path: str) -> SourceRecord` — used by `pipeline.py` (Task 6).

- [ ] **Step 1: Write the failing test**

`tests/test_source_reader.py`:
```python
from engine.source_reader import read_source_file
from tests.helpers import make_source_file


def test_reads_address_period_and_fee(tmp_path):
    path = tmp_path / "building_001.xlsx"
    make_source_file(path, "123 Main St", "2025-06", 2500)

    record = read_source_file(str(path))

    assert record.source_file == "building_001.xlsx"
    assert record.raw_address == "123 Main St"
    assert record.raw_period == "2025-06"
    assert record.raw_fee == 2500


def test_reads_blank_fee_as_none(tmp_path):
    path = tmp_path / "building_002.xlsx"
    make_source_file(path, "456 Elm Ave", "2025-06", None)

    record = read_source_file(str(path))

    assert record.raw_fee is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_source_reader.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.source_reader'`

- [ ] **Step 3: Write minimal implementation**

`engine/source_reader.py`:
```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_source_reader.py -v`
Expected: 2 passed

- [ ] **Step 5: Commit**

```bash
git add engine/source_reader.py tests/test_source_reader.py
git commit -m "Add per-building source file reader"
```

---

## Task 6: Pipeline orchestration (matching, validation, duplicate detection)

**Files:**
- Create: `engine/pipeline.py`
- Test: `tests/test_pipeline.py`

**Interfaces:**
- Consumes: `load_master_list` (Task 2), `validate_fee` (Task 3), `match_building` (Task 4), `read_source_file`/`SourceRecord` (Task 5), `make_master_list_file`/`make_source_file` test helpers (Task 2).
- Produces: `ImportRow` dataclass (`building_code: str`, `period: str`, `fee: float`), `ReviewRow` dataclass (`source_file: str`, `raw_address: str`, `raw_fee: str`, `reason: str`), and `run_pipeline(inbox_dir: str, master_list_path: str) -> tuple[list[ImportRow], list[ReviewRow]]` — used by `cli.py` (Task 8).
- `reason` is one of: `"unmatched_address"`, `"invalid_fee"`, `"duplicate"`.

- [ ] **Step 1: Write the failing test**

`tests/test_pipeline.py`:
```python
from engine.pipeline import run_pipeline
from tests.helpers import make_master_list_file, make_source_file


def _setup(tmp_path):
    inbox = tmp_path / "Inbox"
    inbox.mkdir()
    master_path = tmp_path / "master.xlsx"
    return inbox, master_path


def test_matched_valid_building_goes_to_import_rows(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", 2500)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert len(import_rows) == 1
    assert import_rows[0].building_code == "JP-001"
    assert import_rows[0].period == "2025-06"
    assert import_rows[0].fee == 2500.0
    assert review_rows == []


def test_unmatched_address_goes_to_review_rows(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "999 Unknown Ave", "2025-06", 2500)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert import_rows == []
    assert len(review_rows) == 1
    assert review_rows[0].reason == "unmatched_address"
    assert review_rows[0].source_file == "b1.xlsx"


def test_invalid_fee_on_matched_building_goes_to_review_rows(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", None)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert import_rows == []
    assert len(review_rows) == 1
    assert review_rows[0].reason == "invalid_fee"


def test_duplicate_building_flags_both_instances(tmp_path):
    inbox, master_path = _setup(tmp_path)
    make_master_list_file(master_path, [("123 Main St", "JP-001")])
    make_source_file(inbox / "b1.xlsx", "123 Main St", "2025-06", 2500)
    make_source_file(inbox / "b2.xlsx", "123 Main St", "2025-06", 2600)

    import_rows, review_rows = run_pipeline(str(inbox), str(master_path))

    assert import_rows == []
    assert len(review_rows) == 2
    assert all(row.reason == "duplicate" for row in review_rows)
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_pipeline.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.pipeline'`

- [ ] **Step 3: Write minimal implementation**

`engine/pipeline.py`:
```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_pipeline.py -v`
Expected: 4 passed

- [ ] **Step 5: Commit**

```bash
git add engine/pipeline.py tests/test_pipeline.py
git commit -m "Add pipeline orchestration with duplicate detection"
```

---

## Task 7: Output writer

**Files:**
- Create: `engine/output_writer.py`
- Test: `tests/test_output_writer.py`

**Interfaces:**
- Consumes: `ImportRow`, `ReviewRow` dataclasses from Task 6.
- Produces: `write_yardi_import(rows: list[ImportRow], path: str) -> None` and `write_review_log(rows: list[ReviewRow], path: str) -> None` — used by `cli.py` (Task 8).

- [ ] **Step 1: Write the failing test**

`tests/test_output_writer.py`:
```python
import csv

from engine.output_writer import write_review_log, write_yardi_import
from engine.pipeline import ImportRow, ReviewRow


def test_writes_yardi_import_csv(tmp_path):
    path = tmp_path / "yardi_import.csv"
    rows = [ImportRow(building_code="JP-001", period="2025-06", fee=2500.5)]

    write_yardi_import(rows, str(path))

    with open(path, newline="") as f:
        reader = list(csv.reader(f))

    assert reader[0] == ["BuildingCode", "Period", "ManagementFee"]
    assert reader[1] == ["JP-001", "2025-06", "2500.50"]


def test_writes_review_log_csv(tmp_path):
    path = tmp_path / "review_log.csv"
    rows = [
        ReviewRow(
            source_file="b1.xlsx",
            raw_address="999 Unknown Ave",
            raw_fee="2500",
            reason="unmatched_address",
        )
    ]

    write_review_log(rows, str(path))

    with open(path, newline="") as f:
        reader = list(csv.reader(f))

    assert reader[0] == ["SourceFile", "RawAddress", "RawFee", "Reason"]
    assert reader[1] == ["b1.xlsx", "999 Unknown Ave", "2500", "unmatched_address"]
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_output_writer.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.output_writer'`

- [ ] **Step 3: Write minimal implementation**

`engine/output_writer.py`:
```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_output_writer.py -v`
Expected: 2 passed

- [ ] **Step 5: Commit**

```bash
git add engine/output_writer.py tests/test_output_writer.py
git commit -m "Add Yardi import and review log CSV writers"
```

---

## Task 8: CLI entry point

**Files:**
- Create: `engine/cli.py`
- Test: `tests/test_cli.py`

**Interfaces:**
- Consumes: `run_pipeline` (Task 6), `write_yardi_import`/`write_review_log` (Task 7), `make_master_list_file`/`make_source_file` test helpers (Task 2).
- Produces: `main(argv: list[str] | None = None) -> int` — this is what the VBA macro invokes via `python engine/cli.py --inbox ... --master ... --period ... --outdir ...` (Task 10).

- [ ] **Step 1: Write the failing test**

`tests/test_cli.py`:
```python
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
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_cli.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'engine.cli'`

- [ ] **Step 3: Write minimal implementation**

`engine/cli.py`:
```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_cli.py -v`
Expected: 1 passed

- [ ] **Step 5: Run the full test suite**

Run: `pytest -v`
Expected: All tests across all modules pass (19 tests total: 4 normalize + 2 master_list + 7 validate + 3 matcher + 2 source_reader + 4 pipeline + 2 output_writer + 1 cli = 25... count will match whatever ran; confirm 0 failures).

- [ ] **Step 6: Commit**

```bash
git add engine/cli.py tests/test_cli.py
git commit -m "Add CLI entry point for the fee import pipeline"
```

---

## Task 9: Sample demo dataset

**Files:**
- Create: `sample_data/generate_sample_data.py`

**Interfaces:**
- Consumes: nothing from `engine/` — writes raw `.xlsx` files directly with openpyxl in the same format `source_reader.py` and `master_list.py` expect.
- Produces: `sample_data/output/master_building_list.xlsx` and `sample_data/output/Inbox/*.xlsx` (47 files, 45 buildings) — used by Task 10's demo walkthrough and by the pitch materials.

This script is a one-off data generator, not part of the shipped engine — it's verified by running it and inspecting the counts, not by a pytest suite.

- [ ] **Step 1: Write the generator**

`sample_data/generate_sample_data.py`:
```python
import os
import random

from openpyxl import Workbook

BUILDINGS = [
    ("3200 Wilshire Blvd", "JP-001"),
    ("550 S Serrano Ave", "JP-002"),
    ("621 S Western Ave", "JP-003"),
    ("3435 Wilshire Blvd", "JP-004"),
    ("900 S Vermont Ave", "JP-005"),
    ("3600 Wilshire Blvd", "JP-006"),
    ("700 S Kenmore Ave", "JP-007"),
    ("120 S Hobart Blvd", "JP-008"),
    ("3250 W 6th St", "JP-009"),
    ("450 S Normandie Ave", "JP-010"),
    ("650 S Berendo St", "JP-011"),
    ("3100 W 8th St", "JP-012"),
    ("515 S Oxford Ave", "JP-013"),
    ("3660 Wilshire Blvd", "JP-014"),
    ("800 S Mariposa Ave", "JP-015"),
    ("3500 W 6th St", "JP-016"),
    ("980 S St Andrews Pl", "JP-017"),
    ("300 S Alexandria Ave", "JP-018"),
    ("1200 S Harvard Blvd", "JP-019"),
    ("3730 Wilshire Blvd", "JP-020"),
    ("600 S Catalina St", "JP-021"),
    ("3025 Wilshire Blvd", "JP-022"),
    ("400 S Vermont Ave", "JP-023"),
    ("875 S Western Ave", "JP-024"),
    ("3160 W 7th St", "JP-025"),
    ("1000 S Kingsley Dr", "JP-026"),
    ("310 S Manhattan Pl", "JP-027"),
    ("690 S Ardmore Ave", "JP-028"),
    ("3355 Wilshire Blvd", "JP-029"),
    ("505 S Wilton Pl", "JP-030"),
    ("3210 W 5th St", "JP-031"),
    ("825 S Normandie Ave", "JP-032"),
    ("140 S Oxford Ave", "JP-033"),
    ("3025 W 8th St", "JP-034"),
    ("990 S Kenmore Ave", "JP-035"),
    ("610 S Harvard Blvd", "JP-036"),
    ("3475 Wilshire Blvd", "JP-037"),
    ("200 S Berendo St", "JP-038"),
    ("745 S Mariposa Ave", "JP-039"),
    ("3300 W 6th St", "JP-040"),
    ("880 S Catalina St", "JP-041"),
    ("3600 W 3rd St", "JP-042"),
    ("410 S Alexandria Ave", "JP-043"),
    ("725 S St Andrews Pl", "JP-044"),
    ("3150 W 9th St", "JP-045"),
]

PERIOD = "2025-06"


def write_source_file(path, address, period, fee):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "Building Address"
    ws["B1"] = address
    ws["A2"] = "Period"
    ws["B2"] = period
    ws["A3"] = "Management Fee"
    ws["B3"] = fee
    wb.save(path)


def generate(output_dir):
    inbox_dir = os.path.join(output_dir, "Inbox")
    os.makedirs(inbox_dir, exist_ok=True)

    master_wb = Workbook()
    master_ws = master_wb.active
    master_ws.append(["Address", "Building Code"])
    for address, code in BUILDINGS:
        master_ws.append([address, code])
    master_wb.save(os.path.join(output_dir, "master_building_list.xlsx"))

    random.seed(42)

    # Buildings 0-40 (41 buildings): normal, valid, one file each.
    # Building index 2 (JP-003) uses a reformatted address to exercise normalization.
    for i, (address, code) in enumerate(BUILDINGS[:41], start=1):
        source_address = address.upper() + "." if i == 3 else address
        fee = round(random.uniform(2000, 15000), 2)
        write_source_file(
            os.path.join(inbox_dir, f"building_{i:03d}.xlsx"),
            source_address,
            PERIOD,
            fee,
        )

    # Building index 44 (JP-045): the 42nd normal, valid building.
    write_source_file(
        os.path.join(inbox_dir, "building_042.xlsx"),
        BUILDINGS[44][0],
        PERIOD,
        round(random.uniform(2000, 15000), 2),
    )

    # Building index 41 (JP-042): blank fee -> flagged for review.
    write_source_file(
        os.path.join(inbox_dir, "building_043.xlsx"),
        BUILDINGS[41][0],
        PERIOD,
        None,
    )

    # Building index 42 (JP-043): non-numeric fee -> flagged for review.
    write_source_file(
        os.path.join(inbox_dir, "building_044.xlsx"),
        BUILDINGS[42][0],
        PERIOD,
        "not a number",
    )

    # Building index 43 (JP-044): submitted twice -> both flagged as duplicates.
    write_source_file(
        os.path.join(inbox_dir, "building_045a.xlsx"), BUILDINGS[43][0], PERIOD, 4200.00
    )
    write_source_file(
        os.path.join(inbox_dir, "building_045b.xlsx"), BUILDINGS[43][0], PERIOD, 4200.00
    )

    # Address that isn't in the master list at all -> flagged as unmatched.
    write_source_file(
        os.path.join(inbox_dir, "building_999.xlsx"), "999 Unknown Ave", PERIOD, 4500.00
    )


if __name__ == "__main__":
    output_dir = os.path.join(os.path.dirname(__file__), "output")
    generate(output_dir)
    print(f"Sample data written to {output_dir}")
    print("45 buildings in master list; 47 source files in Inbox/")
    print("Expect: 42 clean rows, 5 flagged for review when the pipeline runs.")
```

- [ ] **Step 2: Run the generator**

Run: `python sample_data/generate_sample_data.py`
Expected: prints the summary; `sample_data/output/master_building_list.xlsx` and 47 files under `sample_data/output/Inbox/` exist.

- [ ] **Step 3: Run the pipeline against the generated data and verify the expected counts**

Run:
```bash
python engine/cli.py \
  --inbox sample_data/output/Inbox \
  --master sample_data/output/master_building_list.xlsx \
  --period 2025-06 \
  --outdir sample_data/output/Output
```
Expected output:
```
42 buildings processed successfully.
5 flagged for review.
```

- [ ] **Step 4: Spot-check the output files**

Run: `cat sample_data/output/Output/review_log_2025-06.csv`
Expected: 5 data rows with reasons `invalid_fee` (x2), `duplicate` (x2), `unmatched_address` (x1).

- [ ] **Step 5: Commit**

```bash
git add sample_data/
git commit -m "Add recreated sample demo dataset and generated output"
```

---

## Task 10: Excel control workbook (VBA)

**Files:**
- Create: `control_workbook/ImportMacro.bas`
- Create: `control_workbook/README.md`

**Interfaces:**
- Consumes: `engine/cli.py`'s command-line interface (Task 8) — invoked as a subprocess, not a Python import (VBA can't import Python modules).
- Produces: nothing consumed by other tasks — this is the top-level user-facing entry point.

This task cannot be automatically tested in this environment (no Excel/VBA runtime available here). The deliverable is the `.bas` module source plus written setup/manual-verification instructions for when the user has Excel available.

- [ ] **Step 1: Write the VBA module**

`control_workbook/ImportMacro.bas`:
```vba
Attribute VB_Name = "ImportMacro"
Option Explicit

Sub RunMonthlyImport()
    Dim period As String
    Dim basePath As String
    Dim cmd As String
    Dim shellObj As Object
    Dim exitCode As Long
    Dim fso As Object
    Dim cleanFile As String
    Dim reviewFile As String
    Dim cleanCount As Long
    Dim reviewCount As Long

    period = InputBox("Enter the period to process (e.g. 2025-06):", "Run Monthly Import")
    If period = "" Then Exit Sub

    basePath = ThisWorkbook.Path

    cmd = "python """ & basePath & "\engine\cli.py"" --inbox """ & basePath & _
          "\Inbox"" --master """ & basePath & "\master_building_list.xlsx"" --period """ & _
          period & """ --outdir """ & basePath & "\Output"""

    Set shellObj = CreateObject("WScript.Shell")
    exitCode = shellObj.Run(cmd, 0, True)

    If exitCode <> 0 Then
        MsgBox "Import failed (exit code " & exitCode & ")." & vbCrLf & _
               "Check that Python is installed and on PATH, and that the Inbox/master list exist.", _
               vbCritical, "Monthly Import Failed"
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    cleanFile = basePath & "\Output\yardi_import_" & period & ".csv"
    reviewFile = basePath & "\Output\review_log_" & period & ".csv"

    cleanCount = CountDataRows(fso, cleanFile)
    reviewCount = CountDataRows(fso, reviewFile)

    MsgBox cleanCount & " buildings processed successfully." & vbCrLf & _
           reviewCount & " flagged for review." & vbCrLf & vbCrLf & _
           "See the Output folder for details.", _
           vbInformation, "Monthly Import Complete"
End Sub

Private Function CountDataRows(fso As Object, filePath As String) As Long
    Dim ts As Object
    Dim lineCount As Long

    If Not fso.FileExists(filePath) Then
        CountDataRows = 0
        Exit Function
    End If

    Set ts = fso.OpenTextFile(filePath, 1)
    lineCount = -1 ' first line is the header
    Do While Not ts.AtEndOfStream
        ts.ReadLine
        lineCount = lineCount + 1
    Loop
    ts.Close

    If lineCount < 0 Then lineCount = 0
    CountDataRows = lineCount
End Function
```

- [ ] **Step 2: Write setup + manual verification instructions**

`control_workbook/README.md`:
```markdown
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
```

- [ ] **Step 3: Commit**

```bash
git add control_workbook/
git commit -m "Add Excel control workbook macro and setup instructions"
```

---

## Task 11: Top-level README

**Files:**
- Create: `README.md`

**Interfaces:**
- Consumes: nothing — ties together all prior tasks for a reader encountering the repo for the first time.

- [ ] **Step 1: Write the README**

`README.md`:
```markdown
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

See `control_workbook/README.md` for wiring up the Excel button.

## Project layout

- `engine/` — the Python logic (parsing, matching, validating, output)
- `tests/` — automated tests for everything in `engine/`
- `sample_data/` — recreated demo dataset generator + generated output
- `control_workbook/` — the Excel `.xlsm` macro and setup instructions
```

- [ ] **Step 2: Run the full test suite one more time**

Run: `pytest -v`
Expected: all tests pass, 0 failures.

- [ ] **Step 3: Commit**

```bash
git add README.md
git commit -m "Add top-level README"
```
