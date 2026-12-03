# -*- coding: utf-8 -*-
import os, sys
from openpyxl import load_workbook
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(ROOT, "回归验证清单.xlsx")
wb = load_workbook(XLSX, data_only=True)
ws = wb["回归验证清单"]
for r in ws.iter_rows(values_only=True):
    cells = ["" if v is None else str(v) for v in r]
    if not any(cells):
        continue
    print(" | ".join(cells))
