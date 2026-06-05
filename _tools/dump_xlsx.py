# -*- coding: utf-8 -*-
import glob, openpyxl
path = glob.glob(r"P:\P35\*test*points*.xlsx")[0]
print("FILE:", path)
wb = openpyxl.load_workbook(path, data_only=True)
for ws in wb.worksheets:
    print("SHEET:", ws.title, ws.max_row, "x", ws.max_column)
    for row in ws.iter_rows(values_only=True):
        vals = [str(v)[:60] if v is not None else "" for v in row]
        if any(vals):
            print(" | ".join(vals))
