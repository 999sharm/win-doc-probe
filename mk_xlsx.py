#!/usr/bin/env python3
"""Build a small xlsx with formulas (used to test recalculation on the runner)."""
import os

from openpyxl import Workbook

os.makedirs("out", exist_ok=True)
wb = Workbook()
ws = wb.active
ws.title = "Смета"
for r in [("Наименование", "Кол-во", "Цена", "Сумма"),
          ("Услуга 1", 2, 1500, "=B2*C2"),
          ("Услуга 2", 3, 2500, "=B3*C3"),
          ("Итого", "", "", "=SUM(D2:D3)")]:
    ws.append(r)
wb.save("out/calc_probe.xlsx")
print("saved out/calc_probe.xlsx")
