"""Build one example workbook, read it back, edit a cell, add a sheet."""

import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from sheetforge import add_sheet, create_workbook, describe, edit_cell, read_workbook, workbook_from_csv  # noqa: E402

OUT = tempfile.mkdtemp(prefix="sheetforge-example-")
path = os.path.join(OUT, "sales.xlsx")

print(create_workbook({
    "sheets": [
        {"name": "Sales",
         "rows": [["Month", "Units", "Price"], ["Jan", 12, 9.5], ["Feb", 19, 9.5],
                  ["Mar", 8, 10.0], ["Total", "=SUM(B2:B4)", "=SUM(C2:C4)"]],
         "freeze": "A2", "widths": {"A": 12, "B": 8, "C": 8}},
        {"name": "Notes", "rows": [["Built with sheetforge"]]},
    ],
}, path))
print(read_workbook(path, sheet="Sales"))
print(edit_cell(path, "Sales", "B2", 15))
print(add_sheet(path, "Extra", rows=[["a", 1], ["b", 2]]))
print(describe(path))

csv_path = os.path.join(OUT, "sales.csv")
with open(csv_path, "w", encoding="utf-8") as f:
    f.write("month,units\nJan,12\nFeb,19\n")
print(workbook_from_csv(csv_path, os.path.join(OUT, "from_csv.xlsx")))
print("workbooks in", OUT)
