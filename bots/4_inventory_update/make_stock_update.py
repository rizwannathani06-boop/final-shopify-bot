"""Build a Shopify stock-update CSV from a product export.

Put one product CSV in this folder, then run this script.
Handle, Title, and SKU come from that file.
Location and On hand (new) stay as they are in the template.
Every other template column is kept, and blank ones stay blank.
"""

import csv
import json
import os
from pathlib import Path

FOLDER = Path(__file__).resolve().parent
INPUT_DIR = Path(os.environ.get("BOT_INPUT_DIR") or FOLDER)
OUTPUT_DIR = Path(os.environ.get("BOT_OUTPUT_DIR") or FOLDER)
TEMPLATE_NAME = "Stock Update File - template.csv"
OUTPUT_NAME = "Stock Update File.csv"

# Columns that change per product. Values are read from the input file.
FROM_INPUT = {
    "Handle": ("URL handle", "Handle"),
    "Title": ("Title",),
    "SKU": ("SKU",),
}


def read_csv(path):
    with path.open(newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            raise SystemExit(f"No header row in {path.name}")
        return list(reader.fieldnames), list(reader)


def template_rules(headers, rows):
    """Split template columns into fixed values and columns that vary per product."""
    fixed = {}
    varying = []
    for col in headers:
        values = [(row.get(col) or "").strip() for row in rows]
        unique = {value for value in values if value}
        if len(unique) <= 1:
            fixed[col] = next(iter(unique), "")
        else:
            varying.append(col)
    return fixed, varying


def find_input(folder):
    skip = {TEMPLATE_NAME.lower(), OUTPUT_NAME.lower()}
    candidates = [
        path
        for path in folder.glob("*.csv")
        if path.name.lower() not in skip and "template" not in path.name.lower()
    ]
    if not candidates:
        raise SystemExit(
            "No input CSV found. Put one product export CSV in this folder and run again."
        )
    candidates.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    if len(candidates) > 1:
        print("More than one input CSV found. Using the newest:")
        print(f"  {candidates[0].name}")
    return candidates[0]


def cell(row, names):
    for name in names:
        value = (row.get(name) or "").strip()
        if value:
            return value
    return ""


def main():
    template_path = FOLDER / TEMPLATE_NAME
    if not template_path.exists():
        raise SystemExit(f"Missing template: {TEMPLATE_NAME}")

    headers, template_rows = read_csv(template_path)
    if not template_rows:
        raise SystemExit("Template has a header but no example rows.")

    fixed, varying = template_rules(headers, template_rows)
    unknown = [col for col in varying if col not in FROM_INPUT]
    if unknown:
        raise SystemExit(
            "These template columns change on every row and are not mapped: "
            + ", ".join(unknown)
        )

    input_path = find_input(INPUT_DIR)
    _, input_rows = read_csv(input_path)

    output_rows = []
    seen = set()
    for source in input_rows:
        sku = cell(source, FROM_INPUT["SKU"])
        if not sku:
            continue
        if sku in seen:
            print(f"Skipping duplicate SKU: {sku}")
            continue
        seen.add(sku)

        row = {col: fixed.get(col, "") for col in headers}
        row["Handle"] = cell(source, FROM_INPUT["Handle"])
        row["Title"] = cell(source, FROM_INPUT["Title"])
        row["SKU"] = sku
        output_rows.append(row)

    if not output_rows:
        raise SystemExit(f"No rows with a SKU in {input_path.name}")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_path = OUTPUT_DIR / OUTPUT_NAME
    with output_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(output_rows)

    print(f"Input:    {input_path.name}")
    print(f"Output:   {output_path.name}")
    print(f"Products: {len(output_rows)}")
    print("@@PROGRESS " + json.dumps({"done": len(output_rows), "total": len(output_rows), "item": ""}), flush=True)
    print(f"Location: {fixed.get('Location', '')}")
    print(f"On hand (new): {fixed.get('On hand (new)', '')}")


if __name__ == "__main__":
    main()
