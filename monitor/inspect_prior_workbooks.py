from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path("/private/tmp/cbam_prior_workbooks")


def serialize(value):
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


for path in sorted(ROOT.glob("*.xlsx")):
    wb = load_workbook(path, read_only=True, data_only=False)
    print(f"\n=== {path.name} ===")
    for ws in wb.worksheets:
        print(f"\n--- {ws.title}: {ws.max_row} rows x {ws.max_column} cols ---")
        rows = [
            [serialize(cell) for cell in row]
            for row in ws.iter_rows(values_only=True)
        ]
        print(json.dumps(rows, ensure_ascii=False, indent=2))
