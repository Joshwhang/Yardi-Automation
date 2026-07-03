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
