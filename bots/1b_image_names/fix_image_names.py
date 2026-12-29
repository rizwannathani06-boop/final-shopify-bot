"""Renames the scraped images of the SKUs in a sheet to one clean series: SKU-1, SKU-2, SKU-3 ...

Order in the new series: files named only with a number (1, 2, 3 ...), then the SKU-numbered files
(SKU-4, SKU-7 ...) in their current order, then any other image names. Gaps are closed.
Only image files are renamed; videos and other files stay as they are.
Every rename is written to image_rename_log_<time>.csv so it can be undone by hand.
"""
import csv
import json
import os
import re
import sys
import time
import uuid
from pathlib import Path

from openpyxl import load_workbook

IMAGES_DIR = Path(os.environ["BOT_IMAGES_DIR"])
OUTPUT_DIR = Path(os.environ["BOT_OUTPUT_DIR"])
INPUT_FILE = Path(sys.argv[1])
IMAGE_EXTS = {".webp", ".jpg", ".jpeg", ".png", ".gif"}


def safe_name(name):
    """Same folder naming as the eBay scrape bot."""
    name = re.sub(r"\s*\(TEST\)\s*$", "", name, flags=re.I)
    return re.sub(r'[<>:"/\\|?*\s]+', "_", name).strip("._") or "NO_SKU"


def progress(done, total, item=""):
    print("@@PROGRESS " + json.dumps({"done": done, "total": total, "item": item}), flush=True)


def read_skus(path):
    wb = load_workbook(path, read_only=True)
    try:
        rows = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return []
    head = [str(h or "").strip().lower() for h in rows[0]]
    col = head.index("sku") if "sku" in head else 0
    start = 1 if "sku" in head else 0
    skus = []
    for r in rows[start:]:
        v = str(r[col] if r and len(r) > col and r[col] is not None else "").strip()
        if v and v not in skus:
            skus.append(v)
    return skus


def new_order(folder, prefix):
    plain, numbered, other = [], [], []
    pat = re.compile(re.escape(prefix) + r"-(\d+)", re.I)
    for f in folder.iterdir():
        if not f.is_file() or f.suffix.lower() not in IMAGE_EXTS:
            continue
        if re.fullmatch(r"\d+", f.stem):
            plain.append((int(f.stem), f.name, f))
        elif m := pat.fullmatch(f.stem):
            numbered.append((int(m.group(1)), f.name, f))
        else:
            other.append((0, f.name.lower(), f))
    return [f for group in (plain, numbered, other) for _, _, f in sorted(group)]


def rename_folder(folder, prefix):
    """Returns the list of (old, new) names, [] when the folder is already correct."""
    files = new_order(folder, prefix)
    plan = [(f, folder / f"{prefix}-{i}{f.suffix}") for i, f in enumerate(files, 1)]
    plan = [(f, t) for f, t in plan if f.name != t.name]
    if not plan:
        return []
    tag = uuid.uuid4().hex[:8]
    moved = []
    try:
        for f, t in plan:
            tmp = folder / f"__renaming_{tag}_{len(moved)}{f.suffix}"
            f.rename(tmp)
            moved.append((f, tmp, t))
        for _, tmp, t in moved:
            tmp.rename(t)
    except OSError:
        for f, tmp, t in moved:  # put every file back under its old name
            if not tmp.exists() and t.exists():
                t.rename(tmp)
        for f, tmp, t in moved:
            if tmp.exists():
                tmp.rename(f)
        raise
    return [(f.name, t.name) for f, t in plan]


def main():
    skus = read_skus(INPUT_FILE)
    if not skus:
        print("No SKUs found in the input file. Put the SKUs in column A (or a column named SKU).")
        sys.exit(1)
    print(f"Input: {INPUT_FILE.name} | {len(skus)} SKUs | Images folder: {IMAGES_DIR}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    log_path = OUTPUT_DIR / f"image_rename_log_{time.strftime('%Y%m%d_%H%M%S')}.csv"
    fixed, correct, empty, missing, failed, total_files = [], [], [], [], [], 0
    rows = []
    progress(0, len(skus))
    for n, sku in enumerate(skus, 1):
        prefix = safe_name(sku)
        folder = IMAGES_DIR / prefix
        if not folder.is_dir():
            missing.append(sku)
        elif not new_order(folder, prefix):
            empty.append(sku)
        else:
            try:
                changes = rename_folder(folder, prefix)
            except OSError as e:
                failed.append(sku)
                print(f"[{n}/{len(skus)}] {sku}: could not rename ({e.strerror or e}). "
                      f"Close any program that has these images open and run again. Nothing was changed in this folder.")
            else:
                if changes:
                    fixed.append(sku)
                    total_files += len(changes)
                    rows += [(sku, old, new) for old, new in changes]
                    print(f"[{n}/{len(skus)}] {sku}: renamed {len(changes)} images -> "
                          f"{prefix}-1 ... {prefix}-{len(new_order(folder, prefix))}")
                else:
                    correct.append(sku)
        progress(n, len(skus), sku)

    if rows:
        with open(log_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["SKU", "Old name", "New name"])
            w.writerows(rows)
    print()
    print(f"Finished. Renamed: {len(fixed)} folders ({total_files} images) | Already correct: {len(correct)} | "
          f"No images: {len(empty)} | Folder not found: {len(missing)} | Failed: {len(failed)}")
    if rows:
        print(f"Every old and new name is saved in {log_path.name} (output folder).")
    if missing:
        print("Folder not found for: " + ", ".join(missing))
    if empty:
        print("Folder has no images: " + ", ".join(empty))
    if failed:
        print("Could not rename: " + ", ".join(failed))
        sys.exit(1)


if __name__ == "__main__":
    main()
