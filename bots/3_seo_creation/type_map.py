"""Shared collection sheets: product_types.csv (one row per Type with its product count) and
product_type_map.csv (one row per SKU with its Type). A SKU is counted once; a changed Type moves it."""
import collections
import csv
import os
import re
from pathlib import Path

import product_type

TYPES_HEADER = ["Type", "Products", "First SKU", "Job", "Date added", "Last SKU", "Last added"]
MAP_HEADER = ["SKU", "Type", "Job", "Date added"]


def clean(ptype):
    return product_type.singular(re.sub(r"\s+", " ", ptype or "").strip())


def key(ptype):
    return clean(ptype).lower()


def map_path(types_csv):
    return Path(types_csv).with_name("product_type_map.csv")


def _read(path):
    if not path.exists() or path.stat().st_size == 0:
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _write(path, header, rows):
    tmp = path.with_name(path.stem + "_writing.csv")
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=header, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    try:
        os.replace(tmp, path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise


def record(types_csv, items):
    """items: (type, sku, job, when). Returns (new types, types whose count went up, SKUs moved to another type).
    Raises PermissionError when a sheet is open in Excel; nothing is written then."""
    types_csv = Path(types_csv)
    mpath = map_path(types_csv)
    types = {key(r["Type"]): r for r in _read(types_csv) if (r.get("Type") or "").strip()}
    sku_map = {r["SKU"]: r for r in _read(mpath) if (r.get("SKU") or "").strip()}
    new_types, counted, moved = [], [], []
    for ptype, sku, job, when in items:
        one, sku = clean(ptype), (sku or "").strip()
        if not one:
            continue
        k = key(one)
        if k not in types:
            types[k] = {"Type": one, "Products": 0, "First SKU": sku, "Job": job, "Date added": when}
            new_types.append(one)
        if not sku:
            continue
        old = sku_map.get(sku)
        if old and key(old["Type"]) == k:
            continue
        if old:
            moved.append((sku, old["Type"], one))
        sku_map[sku] = {"SKU": sku, "Type": types[k]["Type"], "Job": job, "Date added": when}
        types[k]["Last SKU"], types[k]["Last added"] = sku, when
        counted.append(types[k]["Type"])
    counts = collections.Counter(key(r["Type"]) for r in sku_map.values())
    for k, r in types.items():
        r["Products"] = counts.get(k, 0)
    if new_types or counted or moved:
        types_csv.parent.mkdir(parents=True, exist_ok=True)
        _write(mpath, MAP_HEADER, list(sku_map.values()))
        _write(types_csv, TYPES_HEADER, list(types.values()))
    return new_types, counted, moved


def count_of(types_csv, ptype):
    for r in _read(Path(types_csv)):
        if key(r.get("Type", "")) == key(ptype):
            return int(r.get("Products") or 0)
    return 0
