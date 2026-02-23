#!/usr/bin/env python3
"""
export_to_csv.py
Exports all 6 canonical AMZN_DCF tabs to individual CSVs.
Output folder: /Users/timothywheels/Downloads/Amazon_Careers/CSV_Export/
"""

import csv
import os
from openpyxl import load_workbook

# ── CONFIG ────────────────────────────────────────────────────────────────────
WORKBOOK_PATH = "/Users/timothywheels/Downloads/Amazon_Careers/AMZN_DCF.xlsx"
OUTPUT_DIR    = "/Users/timothywheels/Downloads/Amazon_Careers/CSV_Export"

# Canonical tabs only — skips duplicates (Evaluator_Scorecard1, Meet_Greet_Prep1)
TARGET_SHEETS = [
    "AMZN_DCF",
    "Moat_ROIC",
    "AWS_Taper",
    "Stress_Test",
    "Evaluator_Scorecard",
    "Meet_Greet_Prep",
]
# ── END CONFIG ────────────────────────────────────────────────────────────────


def export_sheet_to_csv(ws, output_path):
    """Write one worksheet to CSV. Returns row count written."""
    rows_written = 0
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            # Skip rows that are entirely None (blank spacer rows in Excel)
            if all(cell is None for cell in row):
                continue
            # Convert None cells to empty string for clean CSV output
            writer.writerow(["" if cell is None else cell for cell in row])
            rows_written += 1
    return rows_written


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print(f"\n  Loading workbook: {WORKBOOK_PATH}")
    # data_only=True resolves formulas to their last calculated values
    wb = load_workbook(WORKBOOK_PATH, data_only=True)
    available = wb.sheetnames

    print(f"  Sheets found: {available}\n")
    print(f"{'Sheet':<25} {'Status':<12} {'Rows':<8} {'Output File'}")
    print("-" * 80)

    exported, skipped = [], []

    for sheet_name in TARGET_SHEETS:
        if sheet_name not in available:
            print(f"  SKIP  {sheet_name:<20} Not found in workbook")
            skipped.append(sheet_name)
            continue

        ws = wb[sheet_name]
        filename    = f"{sheet_name}.csv"
        output_path = os.path.join(OUTPUT_DIR, filename)
        rows        = export_sheet_to_csv(ws, output_path)

        print(f"  OK    {sheet_name:<20} {rows:<8} rows   {output_path}")
        exported.append(sheet_name)

    print("-" * 80)
    print(f"\n  Exported : {len(exported)} sheets")
    if skipped:
        print(f"  Skipped  : {len(skipped)} -> {skipped}")
    print(f"  Output   : {OUTPUT_DIR}\n")

    print("File sizes:")
    for sheet_name in exported:
        path = os.path.join(OUTPUT_DIR, f"{sheet_name}.csv")
        size = os.path.getsize(path)
        print(f"  {sheet_name}.csv  ->  {size:,} bytes")

    print("\nDone. All CSVs ready to import into Notion.\n")


if __name__ == "__main__":
    main()
