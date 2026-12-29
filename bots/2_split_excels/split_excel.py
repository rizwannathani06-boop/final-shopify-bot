import json
import os
import sys
from copy import copy
from pathlib import Path

import openpyxl

BATCH_SIZE = int(os.environ.get("BOT_BATCH_SIZE") or 10)
OUT_FOLDER = "split"


def progress(done, total, item=""):
    print("@@PROGRESS " + json.dumps({"done": done, "total": total, "item": item}), flush=True)


folder = Path(os.environ.get("BOT_INPUT_DIR") or Path(__file__).resolve().parent)
files = [f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")]
if len(files) != 1:
    sys.exit(f"The input folder must contain exactly 1 Excel file, found: {len(files)}")
src_path = files[0]

wb = openpyxl.load_workbook(src_path)
ws = wb.active

# last row that has real data (empty rows are ignored)
last = 1
for row in ws.iter_rows(min_row=2):
    if any(c.value not in (None, "") for c in row):
        last = row[0].row
total = last - 1
print(f"File: {src_path.name} | data rows: {total}")

out = Path(os.environ.get("BOT_OUTPUT_DIR") or folder / OUT_FOLDER)
out.mkdir(parents=True, exist_ok=True)
for old in out.glob("batch*.xlsx"):  # batches from an earlier, longer file must not survive
    old.unlink()
max_col = ws.max_column
n_batches = (total + BATCH_SIZE - 1) // BATCH_SIZE
progress(0, n_batches)


def copy_row(src_row, dst_ws, dst_row):
    for col in range(1, max_col + 1):
        s = ws.cell(src_row, col)
        d = dst_ws.cell(dst_row, col, s.value)
        if s.has_style:
            d.font = copy(s.font)
            d.fill = copy(s.fill)
            d.border = copy(s.border)
            d.alignment = copy(s.alignment)
            d.number_format = s.number_format
    h = ws.row_dimensions[src_row].height
    if h:
        dst_ws.row_dimensions[dst_row].height = h


batch = 0
for start in range(2, last + 1, BATCH_SIZE):
    batch += 1
    end = min(start + BATCH_SIZE - 1, last)
    nwb = openpyxl.Workbook()
    nws = nwb.active
    nws.title = ws.title
    for letter, dim in ws.column_dimensions.items():
        nws.column_dimensions[letter].width = dim.width
    copy_row(1, nws, 1)  # header
    for i, r in enumerate(range(start, end + 1), start=2):
        copy_row(r, nws, i)
    nws.freeze_panes = ws.freeze_panes
    nwb.save(out / f"batch{batch}.xlsx")
    print(f"batch{batch}.xlsx -> rows {start - 1} to {end - 1} ({end - start + 1} records)")
    progress(batch, n_batches, f"batch{batch}.xlsx")

print(f"Done: {batch} files in '{out}'")
