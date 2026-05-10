#!/usr/bin/env python3.11
"""Probe the two roster Excel files to understand the structure."""
import openpyxl
from openpyxl import load_workbook

files = [
    "/projects/sandbox/smmz/铸轧铸锭（一） 26-5-9.xlsx",
    "/projects/sandbox/smmz/其余分厂（二） 26-5-9.xlsx",
]

for f in files:
    print("=" * 100)
    print("FILE:", f)
    print("=" * 100)
    wb = load_workbook(f, data_only=True)
    for sn in wb.sheetnames:
        ws = wb[sn]
        print(f"\n--- sheet: {sn} | dim: {ws.dimensions} | max_row={ws.max_row} max_col={ws.max_column} ---")
        print(f"merged ranges ({len(ws.merged_cells.ranges)}):")
        for r in list(ws.merged_cells.ranges):
            print(" ", r)
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=False):
            line = []
            for c in row:
                v = c.value
                if v is None:
                    continue
                line.append(f"{c.coordinate}={v!r}")
            if line:
                print("  | ".join(line))
