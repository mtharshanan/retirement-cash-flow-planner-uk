"""Write a person's inputs into a plan workbook by defined name.

Usage:
    python set_inputs.py WORKBOOK.xlsx INPUTS.json

INPUTS.json maps defined names (see references/workbook-architecture.md) to values, e.g.
    {"Name_1": "Alex", "Birth_1": 1968, "BirthM_1": 7, "StopDate_1": "2035-04-05",
     "PotVal_1_A": 145000, "Region": "Rest of UK", "Inc_2": 0}

Dates are written as "YYYY-MM-DD". Percentages are fractions (0.05 = 5%).
The annuity rate table is written whole: "RateTbl": 5 rows (ages 55, 60, 65, 70, 75) of
4 rates (Level, 3%, 5%, Inflation-linked), with "RateSource" naming the source and date.
Only input cells (blue text on Assumptions) should be set. The script refuses to
overwrite a formula cell, except CmpYr_1, CmpYr_2 and AnnTarget,
and reports any unknown name. Run it once with every input; check the report.
"""
import json
import re
import sys
from datetime import datetime

from openpyxl import load_workbook

FORMULA_OK = {"CmpYr_1", "CmpYr_2", "AnnTarget"}
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

path, inputs_path = sys.argv[1], sys.argv[2]
with open(inputs_path, encoding="utf-8") as fh:
    inputs = json.load(fh)

wb = load_workbook(path)
problems, done = [], 0
for name, value in inputs.items():
    if name not in wb.defined_names:
        problems.append(f"unknown name: {name}")
        continue
    sheet, ref = wb.defined_names[name].attr_text.split("!")
    if ":" in ref:
        if name == "RateTbl" and isinstance(value, list):
            # rows for ages 55, 60, 65, 70, 75; columns Level, 3%, 5%, Inflation-linked
            ws = wb[sheet.strip("'")]
            first = ws[ref.split(":")[0].replace("$", "")]
            if len(value) != 5 or any(len(r) != 4 for r in value):
                problems.append("RateTbl needs 5 rows (ages 55-75) of 4 rates")
                continue
            for i, r in enumerate(value):
                for j, v in enumerate(r):
                    ws.cell(first.row + i, first.column + j).value = v
            done += 1
            continue
        problems.append(f"{name} is a range, not a single input")
        continue
    cell = wb[sheet.strip("'")][ref.replace("$", "")]
    if isinstance(cell.value, str) and cell.value.startswith("=") and name not in FORMULA_OK:
        problems.append(f"{name} is a formula cell; not overwritten")
        continue
    if isinstance(value, str) and DATE_RE.match(value):
        value = datetime.strptime(value, "%Y-%m-%d")
    cell.value = value
    done += 1

wb.save(path)
print(json.dumps({"set": done, "problems": problems}, indent=2))
