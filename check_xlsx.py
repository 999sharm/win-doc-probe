#!/usr/bin/env python3
"""Read cached formula values from a recalculated xlsx (LibreOffice output)."""
import json
import sys

from openpyxl import load_workbook

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass

path = sys.argv[1] if len(sys.argv) > 1 else "recalc/calc_probe.xlsx"
wb = load_workbook(path, data_only=True)
ws = wb.active
vals = [c.value for c in ws["D"]]
res = {"file": path, "cached": vals, "ok": vals[1:4] == [3000, 7500, 10500]}
with open("out/xlsx_recalc.json", "w", encoding="utf-8") as f:
    json.dump(res, f, ensure_ascii=False, indent=2)
print(json.dumps(res, ensure_ascii=False))
sys.exit(0 if res["ok"] else 1)
