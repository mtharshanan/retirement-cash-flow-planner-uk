"""Print a compact summary of a recalculated plan workbook (for the handover message).

Usage:
    python summarise.py WORKBOOK.xlsx [YEARS_TO_SHOW]

Run check_workbook.py first so the workbook holds calculated values.
Prints the Cover key figures, the Comparison table and a short year-by-year table.
"""
import sys
from openpyxl import load_workbook

wb = load_workbook(sys.argv[1], data_only=True)
show = int(sys.argv[2]) if len(sys.argv) > 2 else 8


def fmt(v):
    if isinstance(v, float):
        return f"{v:,.0f}"
    return "" if v is None else str(v)


C = wb["Cover"]
print("KEY FIGURES")
for r in range(6, 26):
    a, b = C.cell(r, 2).value, C.cell(r, 3).value
    if a and b is not None:
        print(f"  {a}: {fmt(b)}")
print("\nCOMPARISON")
Cm = wb["Comparison"]
for r in range(4, 15):
    print("  " + " | ".join(fmt(c.value) for c in Cm[r][:7]))
P = wb["Phase Plan"]
want = ("Tax year", "PHASE", "TOTAL GROSS INCOME", "Income tax", "NET INCOME AFTER TAX", "TOTAL REGULAR SPENDING",
        "NET CASH FLOW FOR THE YEAR", "UNFUNDED SHORTFALL (change the plan if not zero)")
print("\nFIRST YEARS (Phase Plan)")
for r in range(1, P.max_row + 1):
    lab = P.cell(r, 1).value
    if lab in want:
        print(f"  {lab[:28]:28} " + " ".join(f"{fmt(P.cell(r, c).value)[:14]:>14}" for c in range(2, 2 + show)))
