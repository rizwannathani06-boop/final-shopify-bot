"""AU Shopify automation dashboard.

Runs the five bots in ../bots as subprocesses, only when the user clicks Run.
Every job has its own folder in ../jobs; old jobs stay there and can be opened and resumed.
A bot type can run in only one job at a time because each bot uses one shared Chrome profile.
"""
import csv
import ctypes
import json
import queue
import os
import random
from datetime import datetime
import re
import shutil
import subprocess
import sys
import threading
import time
from collections import deque
from pathlib import Path

import openpyxl
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

ROOT = Path(__file__).resolve().parent.parent
BOTS_DIR = ROOT / "bots"
JOBS = ROOT / "jobs"
TYPES_CSV = ROOT / "collections" / "product_types.csv"  # one sheet shared by every job
ACTIVE_FILE = JOBS / "_active.json"
TMP = ROOT / "_tmp"
REVIEWS_ROOT = ROOT / "collections reviews"

IMG = {"scraped": "images/1_scraped", "seo": "images/2_seo_renamed", "final": "images/3_final"}
IMG_LABEL = {"scraped": "Scraped images", "seo": "SEO renamed images", "final": "Final edited images"}
IMAGE_EXTS = {".webp", ".jpg", ".jpeg", ".png", ".gif"}
LIMIT_EXIT_CODE = 3

BOTS = {
    "scrape": {
        "step": 1, "name": "Product Scrap", "unit": "products", "resumable": True,
        "desc": "Collects the product from eBay or Amazon, or imports an already scraped Costway sheet. "
                "Choose the source when you click Run. All three save into the Product Scrap folder used by the later steps.",
        "script": BOTS_DIR / "1_ebay_scrap" / "bot.py",
        "sources": {
            "ebay": BOTS_DIR / "1_ebay_scrap" / "bot.py",
            "amazon": BOTS_DIR / "amazon_scrape" / "bot.py",
            "costway": BOTS_DIR / "costway_import" / "bot.py",
        },
        "input": "product scrap/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "eBay or Amazon: column A = SKU, column B = product link. "
                      "Costway: the full sheet (SKU, prices, Image - 01 to Image - 10).",
        "output": "product scrap/output", "images": ["scraped"], "previous": "sku",
    },
    "names": {
        "step": "1+", "eyebrow": "Optional tool after Step 1", "name": "Fix Image Names", "unit": "SKUs",
        "resumable": False,
        "desc": "Renames the scraped images of the SKUs in your sheet to one series: SKU-1, SKU-2, SKU-3 ... "
                "Images named 1, 2, 3 come first, then the rest in their current order; gaps are closed.",
        "script": BOTS_DIR / "1b_image_names" / "fix_image_names.py",
        "input": "1b_image_names/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "Excel file with the SKUs in column A (or a column named SKU); links are ignored",
        "output": "1b_image_names/output", "images": ["scraped"], "previous": "scrape",
    },
    "split": {
        "step": 2, "name": "Split Sheets", "unit": "batches", "resumable": False,
        "desc": "Splits the scraped sheet into batch files of 10 products each.",
        "script": BOTS_DIR / "2_split_excels" / "split_excel.py",
        "input": "2_split/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "output.xlsx from Step 1 (or any single Excel file)",
        "output": "2_split/output", "images": [], "previous": "scrape",
    },
    "seo": {
        "step": 3, "name": "SEO Optimization", "unit": "products", "resumable": True,
        "desc": "Uses Claude to create SEO columns, descriptions, FAQs, image names and alt text. "
                "Choose Claude Desktop (the chat window) or Local (Claude Code on this PC) when you click Run.",
        "script": BOTS_DIR / "3_seo_creation" / "bot.py",
        "sources": {
            "desktop": BOTS_DIR / "3_seo_creation" / "bot.py",
            "local": BOTS_DIR / "3_seo_creation" / "local_seo.py",
        },
        "default_source": "desktop",
        "input": "3_seo/input", "accept": [".xlsx"], "multi": True,
        "input_hint": "Batch files (batch1.xlsx, batch2.xlsx, ...) from Step 2",
        "output": "3_seo/output", "images": ["scraped", "seo"], "previous": "split",
        "tools": [{"id": "chrome", "label": "Open Claude Chrome"}],
    },
    "inventory": {
        "step": 4, "name": "Inventory Update", "unit": "products", "resumable": False,
        "desc": "Builds the Shopify stock update file from the SEO output CSV.",
        "script": BOTS_DIR / "4_inventory_update" / "make_stock_update.py",
        "input": "4_inventory/input", "accept": [".csv"], "multi": False,
        "input_hint": "Product CSV (products_output.csv from Step 3)",
        "output": "4_inventory/output", "images": [], "previous": "seo",
    },
    "images": {
        "step": 5, "name": "Image Generation", "unit": "images", "resumable": True,
        "desc": "Uses the ChatGPT plugin to edit the SEO renamed images (incl. white background).",
        "script": BOTS_DIR / "5_image_change" / "chatgpt_image_bot.py",
        "input": "5_image_change/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "Excel file with a SKU column (can be built from the Step 3 image folders)",
        "output": IMG["final"], "images": ["seo", "final"], "previous": "seo",
        "actions": [{"id": "dry", "label": "Plan only (dry run)", "args": ["--dry-run"]}],
    },
    "reviewwrite": {
        "step": "4++", "name": "Review writing", "unit": "types", "resumable": True,
        "desc": "Opens the ChatGPT review project and asks for 600 reviews for each product type "
                "from this job that has no folder in collections reviews. A toy type also gets the line "
                "\"this is toy\". The same chat is used for 10 replies, then a new chat starts in the same project.",
        "script": BOTS_DIR / "review_writing" / "bot.py",
        "input": "review writing/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "No file is required. Run uses this job's SEO types that still need a reviews folder.",
        "output": "review writing/output", "images": [],
    },
    "collections": {
        "step": "C", "eyebrow": "Shopify collections (all jobs)", "name": "Collection Making and Uploading",
        "unit": "collections", "resumable": True,
        "desc": "Reads the Collection Status sheet of collections_menu.xlsx. For every collection that is Pending it "
                "sends the collection name to the Claude Desktop project \"write collections details\", fills the "
                "title, description, page title, meta description and URL handle in Shopify, adds one Type condition "
                "with the product types from the Collections Menu sheet, saves, and sets the Status to Done.",
        "script": BOTS_DIR / "collections_create" / "bot.py",
        "input": "collections create/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "No file is required. Run uses collections\\collections_menu.xlsx (close it in Excel first).",
        "output": "collections create/output", "images": [],
        "actions": [{"id": "dry", "label": "Test one (fill, do not save)", "args": ["--dry-run"]}],
        "tools": [{"id": "shopify", "label": "Open Shopify Chrome (log in)"},
                  {"id": "delete_profile", "label": "Delete Shopify profile",
                   "confirm": "Delete the Shopify Chrome profile? You will be logged out and must log in again "
                              "with Open Shopify Chrome before the next run."}],
    },
    "mapping": {
        "step": "M", "eyebrow": "Shopify collections (all jobs)", "name": "Set Collection Mapping",
        "unit": "map", "resumable": False,
        "desc": "Opens the Claude Desktop project \"Shopify collection mapping\", pastes \"please set the collection "
                "map\", presses Enter and waits until Claude replies done.",
        "script": BOTS_DIR / "collection_mapping" / "bot.py",
        "input": "collection mapping/input", "accept": [".xlsx"], "multi": False,
        "input_hint": "No file is required.",
        "output": "collection mapping/output", "images": [],
    },
}
SOURCE_NAMES = {"ebay": "eBay", "amazon": "Amazon", "costway": "Costway",
                "desktop": "Claude Desktop", "local": "Local Claude Code"}
COLLECTIONS_MENU = ROOT / "collections" / "collections_menu.xlsx"
COLLECTIONS_WORK = ROOT / "collections" / "collection_bot"

PREVIOUS_LABEL = {
    "scrape": "Use sku_input.xlsx from SKU Allocation",
    "names": "Use the input file from Product Scrap",
    "split": "Use output.xlsx from Product Scrap",
    "seo": "Use batch files from Step 2",
    "inventory": "Use products_output.csv from Step 3",
    "images": "Build SKU list from Step 3 image folders",
}


def previous_label(job, bot_id):
    label = PREVIOUS_LABEL[bot_id]
    number = section_number(job)
    if number and bot_id != "scrape":
        return f"{label} (section {number})"
    return label


# ------------------------------------------------------------------ jobs and paths
def job_dir(job):
    if not job or not re.fullmatch(r"[\w\- ]{1,80}", job) or job.startswith("_"):
        raise HTTPException(400, "Invalid job name.")
    d = JOBS / job
    if not d.is_dir():
        raise HTTPException(404, f"Job '{job}' was not found.")
    return d


def bp(job, bot_id, key):
    return job_dir(job) / BOTS[bot_id][key]


def scrape_output_dirs(job):
    """Product Scrap folder first, then the older Step 1 folder."""
    found = []
    for rel in ("product scrap/output", "1_scrape/output"):
        folder = job_dir(job) / rel
        if folder.is_dir():
            found.append(folder)
    return found


def _xlsx_data_rows(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            return sum(
                1 for index, row in enumerate(wb.active.iter_rows(values_only=True))
                if index > 0 and any(cell not in (None, "") for cell in row)
            )
        finally:
            wb.close()
    except Exception:
        return 0


def newest_scrape_output(job):
    outs = []
    for folder in scrape_output_dirs(job):
        outs += [p for p in folder.glob("output*.xlsx")
                 if re.fullmatch(r"output(_\d{6})?\.xlsx", p.name) and not p.name.startswith("~$")]
    plan = load_plan(job)
    if plan and plan.get("sections") and plan.get("phase") != "final":
        section_out = auto_dir(job) / "output" / f"section_{plan.get('section_index', 0) + 1:03d}" / "output.xlsx"
        if section_out.is_file():
            outs.append(section_out)
    if not outs:
        return None
    outs.sort(key=lambda p: (_xlsx_data_rows(p), p.stat().st_mtime))
    return outs[-1]


def snapshot_scrape_output(job):
    """Keep a full section copy before a new Costway run overwrites output.xlsx."""
    src = bp(job, "scrape", "output") / "output.xlsx"
    n = _xlsx_data_rows(src)
    if n < 10:
        return
    plan = load_plan(job)
    if not plan or not plan.get("sections") or plan.get("phase") == "final":
        return
    dest = auto_dir(job) / "output" / f"section_{plan.get('section_index', 0) + 1:03d}" / "output.xlsx"
    if dest.is_file() and _xlsx_data_rows(dest) >= n:
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dest)


def newest_scrape_input(job):
    found = []
    for rel in ("product scrap/input", "1_scrape/input"):
        folder = job_dir(job) / rel
        if not folder.is_dir():
            continue
        found += [p for p in folder.glob("*.xlsx") if not p.name.startswith("~$")]
    found.sort(key=lambda p: p.stat().st_mtime)
    return found[-1] if found else None


def img_dir(job, key):
    return job_dir(job) / IMG[key]


def ensure_job_dirs(job):
    for bot_id in BOTS:
        bp(job, bot_id, "input").mkdir(parents=True, exist_ok=True)
        bp(job, bot_id, "output").mkdir(parents=True, exist_ok=True)
    for key in IMG:
        img_dir(job, key).mkdir(parents=True, exist_ok=True)
    (job_dir(job) / "logs").mkdir(parents=True, exist_ok=True)
    paths = review_paths(job)
    paths["input"].mkdir(parents=True, exist_ok=True)
    paths["output"].mkdir(parents=True, exist_ok=True)


def review_paths(job):
    """Reviews Allocation files stay inside the job, the same way every other step does."""
    base = job_dir(job) / "reviews allocation"
    output = base / "output"
    return {
        "root": base,
        "input": base / "input",
        "output": output,
        "selected": base / "selected_input.json",
        "pending": output / "pending review types.csv",
        "plan": output / "rating plan.csv",
        "sheet": output / "reviews output.csv",
    }


def list_jobs():
    jobs = []
    for d in JOBS.iterdir():
        if d.is_dir() and not d.name.startswith("_"):
            meta = {}
            try:
                meta = json.loads((d / "job.json").read_text(encoding="utf-8"))
            except Exception:
                pass
            jobs.append({"name": d.name, "created": meta.get("created", d.stat().st_ctime)})
    return sorted(jobs, key=lambda j: j["created"], reverse=True)


def create_job(name=None):
    name = (name or "").strip() or time.strftime("Job %Y-%m-%d %H%M")
    name = re.sub(r"[^\w\- ]", "", name)[:80].strip()
    if not name or name.startswith("_"):
        raise HTTPException(400, "Please use letters, numbers, spaces, - or _ in the job name.")
    if (JOBS / name).exists():
        raise HTTPException(409, f"A job named '{name}' already exists.")
    (JOBS / name).mkdir(parents=True)
    (JOBS / name / "job.json").write_text(json.dumps({"name": name, "created": time.time()}), encoding="utf-8")
    ensure_job_dirs(name)
    load_job(name)
    set_active(name)
    return name


def get_active():
    try:
        name = json.loads(ACTIVE_FILE.read_text(encoding="utf-8"))["job"]
        if (JOBS / name).is_dir():
            return name
    except Exception:
        pass
    jobs = list_jobs()
    if jobs:
        set_active(jobs[0]["name"])
        return jobs[0]["name"]
    return create_job()


def set_active(job):
    ACTIVE_FILE.write_text(json.dumps({"job": job}), encoding="utf-8")


def current_section_images(job):
    """Image folders for the section auto is on. None when this job is not working section by section."""
    plan = load_plan(job)
    if not plan or not plan.get("sections") or plan.get("phase") == "final":
        return None
    index = plan.get("section_index", 0)
    if index >= len(plan["sections"]):
        return None
    folder = auto_dir(job) / "output" / f"section_{index + 1:03d}"
    scraped = folder / "1_scraped"
    renamed = folder / "2_seo_renamed"
    scraped.mkdir(parents=True, exist_ok=True)
    renamed.mkdir(parents=True, exist_ok=True)
    return scraped, renamed


def bot_env(job, bot_id):
    env = {"BOT_INPUT_DIR": bp(job, bot_id, "input"), "BOT_OUTPUT_DIR": bp(job, bot_id, "output")}
    section_images = current_section_images(job)
    scraped_dir = section_images[0] if section_images else img_dir(job, "scraped")
    renamed_dir = section_images[1] if section_images else img_dir(job, "seo")
    if bot_id == "scrape":
        env = {"BOT_OUTPUT_FILE": bp(job, bot_id, "output") / "output.xlsx", "BOT_IMAGES_DIR": scraped_dir}
    elif bot_id == "seo":
        env = {"BOT_WORK_DIR": bp(job, bot_id, "output"), "BOT_BATCH_DIR": bp(job, bot_id, "input"),
               "BOT_IMAGES_DIR": scraped_dir, "BOT_RENAMED_DIR": renamed_dir,
               "BOT_TYPES_FILE": TYPES_CSV,
               "BOT_SCRAPE_FILE": newest_scrape_output(job) or (bp(job, "scrape", "output") / "output.xlsx")}
    elif bot_id == "names":
        env["BOT_IMAGES_DIR"] = scraped_dir
    elif bot_id == "images":
        env = {"BOT_IMAGES_DIR": img_dir(job, "seo"), "BOT_INPUT_FILE": single_input(job, bot_id) or "",
               "BOT_OUTPUT_DIR": img_dir(job, "final"), "BOT_WORK_DIR": job_dir(job) / "5_image_change" / "bot_data"}
    elif bot_id == "reviewwrite":
        env = {"BOT_WORK_DIR": bp(job, bot_id, "output"),
               "BOT_SEO_FILE": bp(job, "seo", "output") / "products_output.csv",
               "BOT_REVIEWS_DIR": REVIEWS_ROOT}
    elif bot_id == "collections":
        env = {"BOT_MENU_FILE": COLLECTIONS_MENU, "BOT_WORK_DIR": COLLECTIONS_WORK}
    elif bot_id == "mapping":
        env = {"BOT_WORK_DIR": ROOT / "collections" / "collection_mapping"}
    env["BOT_JOB"] = job
    env["BOT_MASTER_DIR"] = ROOT / "master"
    return {k: str(v) for k, v in env.items()}


def bot_args(job, bot_id):
    if bot_id in ("scrape", "names"):
        return [str(single_input(job, bot_id))]
    return []


# ------------------------------------------------------------------ files
def input_files(job, bot_id):
    b = BOTS[bot_id]
    files = [p for p in bp(job, bot_id, "input").iterdir()
             if p.is_file() and p.suffix.lower() in b["accept"] and not p.name.startswith("~$")]
    return sorted(files, key=lambda p: p.name)


def single_input(job, bot_id):
    files = input_files(job, bot_id)
    return files[0] if files else None


_rows_cache = {}


def count_rows(path):
    st = path.stat()
    key = (str(path), st.st_mtime, st.st_size)
    if key in _rows_cache:
        return _rows_cache[key]
    rows = None
    try:
        if path.suffix.lower() == ".csv":
            with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
                rows = max(sum(1 for _ in csv.reader(f)) - 1, 0)
        elif path.suffix.lower() == ".xlsx":
            wb = openpyxl.load_workbook(path, read_only=True)
            try:
                rows = sum(1 for r in wb.active.iter_rows(min_row=2, values_only=True)
                           if any(v not in (None, "") for v in r))
            finally:
                wb.close()
    except Exception:
        rows = None
    _rows_cache[key] = rows
    return rows


def file_info(path, rows=False):
    st = path.stat()
    info = {"name": path.name, "path": str(path), "size": st.st_size, "mtime": st.st_mtime}
    if rows:
        info["rows"] = count_rows(path)
    return info


FILE_LABELS = {
    "output.xlsx": "Complete products (used by Split Sheets)",
    "duplicates.xlsx": "Duplicate SKUs, counted once",
    "variations_listings.xlsx": "Variation listings (not scraped)",
    "ended_listings.xlsx": "Ended or removed listings",
    "products_output.csv": "Shopify product CSV",
    "Stock Update File.csv": "Shopify stock update file",
}


_point_cache = {}


def scrape_resume_point(job, bot_id="scrape"):
    """(last complete, next) for a listing scraper, read from its input and output files."""
    inp = single_input(job, bot_id)
    out_dir = bp(job, bot_id, "output")
    files = [inp] + [out_dir / n for n in ("output.xlsx", "duplicates.xlsx", "variations_listings.xlsx", "ended_listings.xlsx")]
    key = (bot_id,) + tuple((str(f), f.stat().st_mtime) for f in files if f and f.exists())
    cache_id = (job, bot_id)
    if not inp or len(key) < 3:
        return None
    if _point_cache.get(cache_id, (None,))[0] == key:
        return _point_cache[cache_id][1]

    def rows(path):
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            data = list(wb.active.iter_rows(values_only=True))
        finally:
            wb.close()
        return data

    try:
        jobs = [(str(r[0] or "").strip(), str(r[1]).strip()) for r in rows(inp)[1:] if r and len(r) > 1 and r[1]]
        saved, failed = set(), set()
        for f in files[1:]:
            if not f.exists():
                continue
            data = rows(f)
            head = [str(h or "") for h in data[0]] if data else []
            if "SKU" not in head or "Link" not in head:
                continue
            i_sku, i_link = head.index("SKU"), head.index("Link")
            i_status = head.index("Status") if "Status" in head else None
            for r in data[1:]:
                k = (str(r[i_sku] or ""), str(r[i_link] or ""))
                (failed if i_status is not None and str(r[i_status] or "").startswith("Error") else saved).add(k)
        done = saved - failed
        nxt = next((i for i, k in enumerate(jobs) if k not in done), None)
        last = (len(jobs) if nxt is None else nxt) - 1
        label = lambda i: f"#{i + 1} {jobs[i][0]} (Excel row {i + 2})"
        point = {"last": label(last) if last >= 0 else "", "next": label(nxt) if nxt is not None else ""}
    except Exception:
        point = None
    _point_cache[cache_id] = (key, point)
    return point


def sheet_rows(path):
    if not path.exists():
        return []
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        data = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()
    if not data:
        return []
    head = [str(h or "") for h in data[0]]
    rows = []
    for values in data[1:]:
        if not values or not any(v not in (None, "") for v in values):
            continue
        rows.append({head[i]: values[i] for i in range(min(len(head), len(values))) if head[i]})
    return rows


def scrape_result_files(job):
    out = bp(job, "scrape", "output")
    duplicates = []
    for row in sheet_rows(out / "duplicates.xlsx"):
        sku = str(row.get("SKU") or "").strip()
        if not sku:
            continue
        duplicates.append({
            "sku": sku,
            "same_as": str(row.get("Same as SKU") or "").strip(),
            "link": str(row.get("Link") or "").strip(),
        })
    dup_skus = {item["sku"] for item in duplicates}
    complete = [row for row in sheet_rows(out / "output.xlsx") if str(row.get("SKU") or "").strip() not in dup_skus]
    counts = {
        "Complete": len(complete),
        "Duplicates": len(duplicates),
        "Variations": len(sheet_rows(out / "variations_listings.xlsx")),
        "Ended": len(sheet_rows(out / "ended_listings.xlsx")),
    }
    return counts, duplicates


def output_files(job, bot_id, folder=None):
    if bot_id == "images":
        return []
    out = folder or bp(job, bot_id, "output")
    files = [p for p in out.iterdir() if p.is_file() and not p.name.startswith("~$")]
    order = list(FILE_LABELS)
    files.sort(key=lambda p: (order.index(p.name) if p.name in order else len(order), p.name))
    result = []
    for p in files:
        info = file_info(p, rows=p.suffix.lower() in (".xlsx", ".csv"))
        info["label"] = FILE_LABELS.get(p.name, "")
        result.append(info)
    return result


_img_cache = {}


def section_number(job):
    plan = load_plan(job)
    if not plan or not plan.get("sections") or plan.get("phase") == "final":
        return None
    index = plan.get("section_index", 0)
    if index >= len(plan["sections"]):
        return None
    return index + 1


def section_image_root(job, key):
    """While auto is on a section, scraped and SEO images are that section's folders."""
    section_images = current_section_images(job)
    if section_images and key == "scraped":
        return section_images[0]
    if section_images and key == "seo":
        return section_images[1]
    return img_dir(job, key)


def image_stats(job, key):
    root = section_image_root(job, key)
    hit = _img_cache.get((job, key, str(root)))
    if hit and time.time() - hit[0] < 3:
        return hit[1]
    folders = count = 0
    if root.is_dir():
        for d in os.scandir(root):
            if d.is_dir():
                n = sum(1 for f in os.scandir(d.path) if f.is_file() and Path(f.name).suffix.lower() in IMAGE_EXTS)
                if n:
                    folders += 1
                    count += n
    number = section_number(job)
    label = IMG_LABEL[key]
    if number and key in ("scraped", "seo"):
        label = f"{label} (section {number})"
    stats = {"key": key, "label": label, "path": str(root), "folders": folders, "count": count}
    _img_cache[(job, key, str(root))] = (time.time(), stats)
    return stats


def inside(path, base=ROOT):
    p = Path(path).resolve()
    if p != base and base not in p.parents:
        raise HTTPException(403, "This path is outside the project folder.")
    return p


# ------------------------------------------------------------------ runner
def make_kill_job():
    """Windows job object: when the dashboard exits, every bot (and its Chrome) exits with it."""
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateJobObjectW.restype = wintypes.HANDLE
    handle = k32.CreateJobObjectW(None, None)

    class IO(ctypes.Structure):
        _fields_ = [(n, ctypes.c_ulonglong) for n in ("r", "w", "o", "rb", "wb", "ob")]

    class BASIC(ctypes.Structure):
        _fields_ = [("PerProcessUserTimeLimit", ctypes.c_int64), ("PerJobUserTimeLimit", ctypes.c_int64),
                    ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
                    ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD),
                    ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD),
                    ("SchedulingClass", wintypes.DWORD)]

    class EXTENDED(ctypes.Structure):
        _fields_ = [("Basic", BASIC), ("Io", IO), ("ProcessMemoryLimit", ctypes.c_size_t),
                    ("JobMemoryLimit", ctypes.c_size_t), ("PeakProcessMemoryUsed", ctypes.c_size_t),
                    ("PeakJobMemoryUsed", ctypes.c_size_t)]

    info = EXTENDED()
    info.Basic.LimitFlags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    k32.SetInformationJobObject(wintypes.HANDLE(handle), 9, ctypes.byref(info), ctypes.sizeof(info))

    def assign(proc):
        k32.AssignProcessToJobObject(wintypes.HANDLE(handle), wintypes.HANDLE(int(proc._handle)))

    return assign


try:
    assign_to_job = make_kill_job()
except Exception:
    assign_to_job = lambda proc: None


LOCK = threading.Lock()
STATE = {}     # job -> bot_id -> state dict
LOG_TAIL = {}  # (job, bot_id) -> deque of lines
PROCS = {}     # bot_id -> {"job": job, "proc": Popen}


def blank_state():
    return {"status": "idle", "message": "", "exit_code": None, "started": None, "ended": None,
            "action": None, "wait": None, "stop_reason": None,
            "progress": {"done": 0, "total": 0, "item": "", "start_done": None, "first_ts": None}}


def save_status(job):
    path = job_dir(job) / "status.json"
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(STATE[job], indent=1), encoding="utf-8")
    tmp.replace(path)


def load_job(job):
    saved = {}
    path = job_dir(job) / "status.json"
    if path.exists():
        try:
            saved = json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            saved = {}
    STATE[job] = {}
    for bot_id in BOTS:
        st = blank_state()
        st.update(saved.get(bot_id, {}))
        running_here = PROCS.get(bot_id, {}).get("job") == job
        if st["status"] in ("running", "stopping") and not running_here:
            st["status"], st["wait"], st["stop_reason"] = "stopped", None, None
            st["message"] = stop_message(bot_id, st, "The dashboard was closed while this bot was running.")
        STATE[job][bot_id] = st
        tail = deque(maxlen=400)
        log = job_dir(job) / "logs" / f"{bot_id}.log"
        if log.exists():
            with open(log, encoding="utf-8", errors="replace") as f:
                tail.extend(line.rstrip("\n") for line in deque(f, maxlen=400))
        LOG_TAIL[(job, bot_id)] = tail
    save_status(job)


def remaining(st):
    p = st["progress"]
    return max((p["total"] or 0) - (p["done"] or 0), 0)


def stop_message(bot_id, st, reason):
    b = BOTS[bot_id]
    left = remaining(st)
    if b["resumable"] and left:
        return f"{reason} {left} {b['unit']} left. Click Resume to continue from where it stopped."
    if left:
        return f"{reason} {left} {b['unit']} were not finished. This bot starts from the beginning when run again."
    return reason


LOG_LOCK = threading.Lock()  # only for log lines, so a slow /api/state (holding LOCK) never holds back a bot's log


def add_log(job, bot_id, line):
    with LOG_LOCK:
        LOG_TAIL[(job, bot_id)].append(line)
        with open(job_dir(job) / "logs" / f"{bot_id}.log", "a", encoding="utf-8") as f:
            f.write(line + "\n")


WORKERS_LIVE = {}  # (job, bot) -> the last @@WORKERS line of Local SEO (live worker cards); no LOCK needed


READ_EOF = {}  # id(proc) -> True once the bot's output pipe has ended


def apply_lines(job, bot_id, q):
    """Apply @@PROGRESS / @@STATUS lines under LOCK. Runs apart from the reader, so a slow LOCK (a busy
    /api/state) never stops the pipe from being read - a full pipe would freeze every worker of the bot."""
    while True:
        item = q.get()
        if item is None:
            return
        tag, data = item
        with LOCK:
            st = STATE[job][bot_id]
            if tag == "@@PROGRESS ":
                prog = st["progress"]
                if prog["start_done"] is None:
                    prog["start_done"], prog["first_ts"] = data["done"], time.time()
                prog.update(done=data["done"], total=data["total"], item=data.get("item", ""))
                if data.get("counts"):
                    prog["counts"] = data["counts"]
                if "last" in data or "next" in data:
                    prog["last"], prog["next"] = data.get("last", ""), data.get("next", "")
            elif data.get("state") == "stopped":
                st["stop_reason"] = data.get("message", "")
            else:
                st["wait"] = data if data.get("state") in ("limit", "offline") else None
                if data.get("state") == "limit":
                    add_log(job, bot_id, f"LIMIT: {data.get('message', '')}")
            if q.empty():
                save_status(job)


def reader(job, bot_id, proc):
    WORKERS_LIVE.pop((job, bot_id), None)
    q = queue.Queue()
    applier = threading.Thread(target=apply_lines, args=(job, bot_id, q), daemon=True)
    applier.start()
    try:
        read_lines(job, bot_id, proc, q)
    finally:
        READ_EOF[id(proc)] = True
        q.put(None)
        applier.join(timeout=180)


def read_lines(job, bot_id, proc, q):
    for raw in iter(proc.stdout.readline, b""):
        line = raw.decode("utf-8", errors="replace").rstrip("\r\n")
        if line.startswith("@@WORKERS "):
            try:
                WORKERS_LIVE[(job, bot_id)] = json.loads(line[len("@@WORKERS "):])
            except ValueError:
                pass
            continue
        for tag in ("@@PROGRESS ", "@@STATUS "):
            if line.startswith(tag):
                try:
                    data = json.loads(line[len(tag):])
                except ValueError:
                    data = None
                break
        else:
            add_log(job, bot_id, line)
            continue
        if data is None:
            continue
        q.put((tag, data))


def waiter(job, bot_id, proc, read_thread):
    code = proc.wait()
    read_thread.join(timeout=5)  # a child (e.g. Chrome) can keep the pipe open after the bot has exited
    if READ_EOF.pop(id(proc), False):
        read_thread.join(timeout=180)  # the output has ended: let the last progress/status lines be applied
    with LOCK:
        st = STATE[job][bot_id]
        st["exit_code"], st["ended"] = code, time.time()
        limit = st["wait"]
        st["wait"] = None
        if code == 4 and not st.get("stop_reason"):
            # the bot's own "STOPPED: reason" line, when its @@STATUS line was not read yet
            said = next((l for l in reversed(LOG_TAIL[(job, bot_id)]) if "STOPPED:" in l), "")
            if said:
                st["stop_reason"] = said.split("STOPPED:", 1)[1].strip()
        if st["status"] == "stopping":
            st["status"] = "stopped"
            st["message"] = stop_message(bot_id, st, "Stopped by you.")
        elif code == 0:
            st["status"], st["message"] = "done", "Completed successfully."
        elif code != 0 and st.get("stop_reason"):
            st["status"] = "stopped"
            st["message"] = stop_message(bot_id, st, st["stop_reason"])
        elif code == LIMIT_EXIT_CODE and limit and limit.get("state") == "limit":
            st["status"] = "limit"
            said = limit.get("message", "")
            st["message"] = (f"Usage limit reached with {remaining(st)} {BOTS[bot_id]['unit']} left. "
                             f"Wait until the limit resets, then click Resume to continue from where it stopped."
                             + (f" Message: {said}" if said else ""))
        else:
            last = next((l for l in reversed(LOG_TAIL[(job, bot_id)]) if l.strip()), "")
            st["status"] = "failed"
            st["message"] = stop_message(bot_id, st, f"The bot stopped with an error (exit code {code}): {last[:300]}")
        add_log(job, bot_id, f"===== Finished: {st['status']} (exit code {code}) at {time.strftime('%Y-%m-%d %H:%M:%S')} =====")
        PROCS.pop(bot_id, None)
        save_status(job)
        finished = st["status"]
    try:
        advance_auto(job, bot_id, finished)
    except Exception as error:
        add_log(job, bot_id, f"Auto could not start the next step: {error}")


def start_bot(job, bot_id, action_id, source=""):
    b = BOTS[bot_id]
    args = bot_args(job, bot_id)
    if action_id != "run":
        action = next((a for a in b.get("actions", []) if a["id"] == action_id), None)
        if not action:
            raise HTTPException(404, "Unknown action.")
        args = args + action["args"]
    script = b["script"]
    if bot_id == "scrape":
        source = source or STATE[job][bot_id].get("source") or ""
        if source not in b.get("sources", {}):
            raise HTTPException(400, "Choose eBay, Amazon, or Costway.")
        STATE[job][bot_id]["source"] = source
        script = b["sources"][source]
        snapshot_scrape_output(job)
    elif b.get("sources"):
        # Resume and Auto use the choice made at the last Run
        source = source or STATE[job][bot_id].get("source") or b.get("default_source", "")
        if source not in b["sources"]:
            raise HTTPException(400, "Unknown run mode.")
        STATE[job][bot_id]["source"] = source
        script = b["sources"][source]
    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1", **bot_env(job, bot_id))
    flags = subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.CREATE_NO_WINDOW
    proc = subprocess.Popen([sys.executable, "-u", str(script), *args], cwd=str(script.parent), env=env,
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                            creationflags=flags)
    assign_to_job(proc)
    PROCS[bot_id] = {"job": job, "proc": proc}
    st = STATE[job][bot_id]
    st.update(status="running", message="Running...", exit_code=None, started=time.time(), ended=None,
              action=action_id, wait=None, stop_reason=None,
              progress={"done": 0, "total": 0, "item": "", "start_done": None, "first_ts": None})
    source_name = SOURCE_NAMES.get(STATE[job][bot_id].get("source", ""), "")
    add_log(job, bot_id, f"===== {action_id.title()} started"
            + (f" ({source_name})" if source_name else "")
            + f" at {time.strftime('%Y-%m-%d %H:%M:%S')} =====")
    save_status(job)
    read_thread = threading.Thread(target=reader, args=(job, bot_id, proc), daemon=True)
    read_thread.start()
    threading.Thread(target=waiter, args=(job, bot_id, proc, read_thread), daemon=True).start()


def check_ready(job, bot_id):
    """Return the reason the bot cannot run yet, or None."""
    running = PROCS.get(bot_id)
    if running and running["job"] != job:
        return f"This bot is currently running in job '{running['job']}'. Only one copy can run at a time."
    if bot_id == "reviewwrite":
        seo_file = bp(job, "seo", "output") / "products_output.csv"
        if not seo_file.is_file():
            return "SEO has not saved a product file yet."
        if not missing_review_types(job):
            return "Every product type in this job's SEO file already has a reviews folder."
        return None
    if bot_id == "mapping":
        if PROCS.get("collections"):
            return "Wait until Collection Making and Uploading has finished. Both use Claude Desktop."
        return None
    if bot_id == "collections":
        if PROCS.get("mapping"):
            return "Wait until Set Collection Mapping has finished. Both use Claude Desktop."
        counts = collection_counts()
        if counts is None:
            return f"{COLLECTIONS_MENU} was not found or has no Collection Status sheet."
        if not counts["Pending"] and not (menu_pending_counts() or {}).get("product_types"):
            return "No collection and no new product type has the status Pending."
        return None
    files = input_files(job, bot_id)
    if not files:
        return "Upload an input file first (or use the output of the previous step)."
    if bot_id == "seo" and not any(f.name.lower().startswith("batch") for f in files):
        return "The SEO bot needs batch*.xlsx files."
    pair = {"names": ("scrape", "Product Scrap is downloading images"),
            "scrape": ("names", "Fix Image Names is renaming images")}.get(bot_id)
    if pair and busy_here(job, pair[0]):
        return f"Wait until {pair[1]} in this job has finished."
    return None


_COLLECTION_CACHE = {"mtime": None, "counts": None, "menu_pending": None}


def _sheet_status_counts(book, names):
    """(Pending, Done) rows by Status on the first matching sheet."""
    wanted = {n.strip().lower() for n in names}
    name = next((s for s in book.sheetnames if s.strip().lower() in wanted), None)
    if not name:
        return 0, 0
    rows = book[name].iter_rows(values_only=True)
    head = [str(v or "").strip().lower() for v in next(rows, ())]
    if "status" not in head:
        return 0, 0
    at = head.index("status")
    states = [str(r[at] or "").strip().lower() for r in rows if at < len(r)]
    return states.count("pending"), states.count("done")


def collection_counts():
    """Pending and Active (Status Done) collections in the Collection Status sheet, or None."""
    try:
        mtime = COLLECTIONS_MENU.stat().st_mtime
    except OSError:
        return None
    if _COLLECTION_CACHE["mtime"] == mtime:
        return _COLLECTION_CACHE["counts"]
    counts = None
    menu_pending = {"product_types": 0, "collections": 0}
    try:
        book = openpyxl.load_workbook(COLLECTIONS_MENU, read_only=True, data_only=True)
        try:
            if "Collection Status" in book.sheetnames:
                rows = book["Collection Status"].iter_rows(values_only=True)
                head = [str(v or "").strip().lower() for v in next(rows, ())]
                if "status" in head:
                    at = head.index("status")
                    states = [str(r[at] or "").strip().lower() for r in rows if at < len(r) and any(r)]
                    counts = {"Pending": states.count("pending"), "Active": states.count("done")}
            types_pending, types_done = _sheet_status_counts(book, ("new product type", "new product types"))
            new_pending, new_done = _sheet_status_counts(book, ("new collection", "new collections"))
            menu_pending = {"product_types": types_pending, "product_types_done": types_done,
                            "collections": new_pending, "collections_done": new_done}
        finally:
            book.close()
    except Exception:
        return _COLLECTION_CACHE["counts"]
    _COLLECTION_CACHE.update(mtime=mtime, counts=counts, menu_pending=menu_pending)
    return counts


def menu_pending_counts():
    """Pending rows in New Product Types and New Collections. None when the file cannot be read."""
    if collection_counts() is None and _COLLECTION_CACHE["mtime"] is None:
        return None
    return _COLLECTION_CACHE["menu_pending"]


# ------------------------------------------------------------------ previous-step inputs
def clear_inputs(job, bot_id):
    for p in bp(job, bot_id, "input").iterdir():
        if p.is_file():
            p.unlink()


def use_previous(job, bot_id):
    dest = bp(job, bot_id, "input")
    if bot_id == "scrape":
        return send_sku_to_scrape(job)
    if bot_id == "names":
        src = newest_scrape_input(job)
        if not src:
            raise HTTPException(400, "Product Scrap has no input file yet.")
        clear_inputs(job, bot_id)
        shutil.copy2(src, dest / src.name)
        return f"{src.name} from Product Scrap is now the input."
    if bot_id == "split":
        # output.xlsx, or output_HHMMSS.xlsx when output.xlsx was open in Excel; never the backups
        src = newest_scrape_output(job)
        if not src:
            raise HTTPException(400, "Product Scrap has not produced output.xlsx yet.")
        clear_inputs(job, bot_id)
        shutil.copy2(src, dest / "output.xlsx")
        return f"{src.name} from Product Scrap is now the input."
    if bot_id == "seo":
        batches = sorted(bp(job, "split", "output").glob("batch*.xlsx"))
        if not batches:
            raise HTTPException(400, "Step 2 has not produced any batch files yet.")
        clear_inputs(job, bot_id)
        for f in batches:
            shutil.copy2(f, dest / f.name)
        return f"{len(batches)} batch files from Step 2 are now the input."
    if bot_id == "inventory":
        plan = load_plan(job)
        if plan and plan.get("sections") and plan.get("phase") != "final":
            clear_inputs(job, bot_id)
            count = write_section_products(job, plan, dest / "products_output.csv")
            number = plan.get("section_index", 0) + 1
            if not count:
                raise HTTPException(400, f"SEO has not saved section {number}'s products yet.")
            return f"Section {number}: {count} products from SEO are now the input."
        src = bp(job, "seo", "output") / "products_output.csv"
        if not src.exists():
            raise HTTPException(400, "Step 3 has not produced products_output.csv yet.")
        clear_inputs(job, bot_id)
        shutil.copy2(src, dest / "products_output.csv")
        return "products_output.csv from Step 3 is now the input."
    if bot_id == "images":
        src = section_image_root(job, "seo")
        skus = sorted(d.name for d in src.iterdir()
                      if d.is_dir() and any(f.suffix.lower() in IMAGE_EXTS for f in d.iterdir()))
        if not skus:
            raise HTTPException(400, "Step 3 has not produced any renamed image folders yet.")
        clear_inputs(job, bot_id)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["SKU"])
        for s in skus:
            ws.append([s])
        wb.save(dest / "input.xlsx")
        number = section_number(job)
        where = f" from section {number}" if number else ""
        return f"input.xlsx created with {len(skus)} SKUs{where}."
    raise HTTPException(400, "This step has no previous step.")


# ------------------------------------------------------------------ API
app = FastAPI(title="AU Shopify Automation")


@app.on_event("startup")
def startup():
    JOBS.mkdir(parents=True, exist_ok=True)
    for j in list_jobs():
        ensure_job_dirs(j["name"])
        load_job(j["name"])
    get_active()


def display_status(job, bot_id):
    st = STATE[job][bot_id]
    if st["status"] == "running" and st["wait"]:
        return "waiting"
    if st["status"] == "idle" and not check_ready(job, bot_id):
        return "ready"
    return st["status"]


def bot_view(job, bot_id):
    b = BOTS[bot_id]
    st = STATE[job][bot_id]
    prev = b.get("previous")
    progress = dict(st["progress"])
    duplicates = []
    if bot_id == "scrape" and not busy_here(job, bot_id):
        if not progress.get("next"):
            progress.update(scrape_resume_point(job, bot_id) or {})
        counts, duplicates = scrape_result_files(job)
        if any(counts.values()):
            progress["counts"] = counts
        progress["duplicates"] = duplicates
    message = st["message"]
    left = remaining(st)
    if bot_id == "reviewwrite" and not busy_here(job, bot_id):
        needed = missing_review_types(job)
        progress["done"] = 0
        progress["total"] = len(needed)
        left = len(needed)
        if st["status"] == "stopped" and left:
            reason = st.get("stop_reason") or "Stopped."
            message = f"{reason} {left} types left. Click Resume to continue from where it stopped."
    if bot_id == "collections" and not busy_here(job, bot_id):
        counts = collection_counts() or {"Pending": 0, "Active": 0}
        progress.update(done=counts["Active"], total=counts["Pending"] + counts["Active"], counts=counts)
        left = counts["Pending"]
    split_outputs = None
    if bot_id == "split":
        batches = section_batches_dir(job)
        if batches and batches.is_dir() and any(batches.glob("batch*.xlsx")):
            split_outputs = (output_files(job, bot_id, batches), batches)
    return {
        "id": bot_id, "step": b["step"], "eyebrow": b.get("eyebrow", f"Step {b['step']} of {sum(isinstance(x['step'], int) for x in BOTS.values())}"), "name": b["name"], "desc": b["desc"], "unit": b["unit"],
        "resumable": b["resumable"],
        **{k: st[k] for k in ("status", "exit_code", "started", "ended", "action", "wait")},
        "message": message,
        "display": display_status(job, bot_id),
        "progress": progress, "duplicates": duplicates, "remaining": left,
        "workers": WORKERS_LIVE.get((job, bot_id)),
        "inputs": [file_info(p, rows=True) for p in input_files(job, bot_id)],
        "input_dir": str(bp(job, bot_id, "input")), "input_hint": b["input_hint"],
        "accept": b["accept"], "multi": b["multi"],
        "previous": {"id": prev, "label": previous_label(job, bot_id)} if prev else None,
        "outputs": split_outputs[0] if split_outputs else output_files(job, bot_id),
        "output_dir": str(split_outputs[1] if split_outputs else bp(job, bot_id, "output")),
        "images": [image_stats(job, k) for k in b["images"]],
        "actions": b.get("actions", []), "tools": b.get("tools", []),
        "ready_error": check_ready(job, bot_id),
        "log": list(LOG_TAIL[(job, bot_id)])[-250:],
        **({"types_count": types_count(), "vendor": seo_vendor(),
            "source": st.get("source") or b.get("default_source", "")} if bot_id == "seo" else {}),
        **({"instruction": review_instruction()} if bot_id == "reviewwrite" else {}),
        **({"shopify_link": collections_link(), "menu_pending": menu_pending_counts()} if bot_id == "collections" else {}),
    }


MASTER_FILES = (
    ("products_master.csv", "All SEO products, from every job"),
    ("scrap_master.xlsx", "All scraped products, from every job"),
    ("source_links.csv", "eBay source link for each SEO SKU"),
)


_master_count = {"key": None, "products": 0}


def master_product_count():
    """Rows in scrap_master.xlsx. Keeps the last good number if the file is busy."""
    path = ROOT / "master" / "scrap_master.xlsx"
    if not path.is_file():
        return 0
    try:
        st = path.stat()
        key = (st.st_mtime, st.st_size)
    except OSError:
        return _master_count["products"]
    if key == _master_count["key"]:
        return _master_count["products"]
    counted = count_rows(path)
    if counted is None:
        return _master_count["products"]
    _master_count["key"] = key
    _master_count["products"] = counted
    return counted


def master_info():
    folder = ROOT / "master"
    files = []
    for name, label in MASTER_FILES:
        path = folder / name
        if path.is_file():
            info = file_info(path, rows=True)
        else:
            info = {"name": name, "path": str(path), "size": 0, "mtime": None, "rows": None, "missing": True}
        info["label"] = label
        files.append(info)
    return {"dir": str(folder), "files": files, "products": master_product_count()}


def types_count():
    try:
        with open(TYPES_CSV, newline="", encoding="utf-8-sig") as f:
            return max(sum(1 for r in csv.reader(f) if r and r[0].strip()) - 1, 0)
    except (OSError, StopIteration):
        return 0


def job_summary(job):
    if job not in STATE:
        load_job(job)
    return {bot_id: {"display": display_status(job, bot_id), "done": st["progress"]["done"],
                     "total": st["progress"]["total"], "remaining": remaining(st)}
            for bot_id, st in STATE[job].items()}


SECTION_SIZE = 100
MIN_QTY_DEFAULT = 4  # only products with a QTY above this go into the sections
STEP_ORDER = ("scrape", "names", "split", "seo", "inventory", "images", "reviewwrite", "reviews")
# Uses its own Chrome profile and only reads the SEO file, so it may run while auto works on the next 100.
SIDE_BOTS = {"reviewwrite"}
SECTION_IDS = {"scrape", "names", "split", "seo"}
FINAL_IDS = {"inventory", "images", "reviewwrite", "reviews"}
STEP_NAMES = {
    "scrape": "Product Scrap", "names": "Fix Image Names", "split": "Split Sheets",
    "seo": "SEO", "inventory": "Inventory Update", "images": "Image Generation",
    "reviewwrite": "Review writing", "reviews": "Reviews Allocation",
}


def header_key(value):
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").strip().lower()).strip()


def auto_dir(job):
    folder = job_dir(job) / "auto"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def load_plan(job):
    path = auto_dir(job) / "plan.json"
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None


def save_plan(job, plan):
    (auto_dir(job) / "plan.json").write_text(json.dumps(plan, indent=1), encoding="utf-8")


def blank_plan(mode="manual"):
    return {
        "mode": mode, "status": "idle", "file_name": "", "rows": 0, "sections": [],
        "section_index": 0, "steps": [], "step_index": 0, "phase": "sections",
        "hold": "", "message": "",
    }


def group_round_view(plan):
    """Every section of the current round and the state of each of its steps, for the cards on the page."""
    group = plan.get("group")
    if not group or plan.get("phase") == "final":
        return None
    ids = [s["id"] for s in plan.get("steps") or [] if s["id"] in ("scrape", "names", "split", "seo", "inventory")]
    rest = [i for i in ids if i not in ("scrape", "names")]
    index, stage, step_at = plan.get("section_index", 0), group.get("stage"), plan.get("step_index", 0)
    live = "waiting" if plan.get("status") == "waiting_manual" else \
        "running" if plan.get("status") == "running" else "paused"
    out = []
    for i in range(group["start"], group["end"] + 1):
        state = {}
        for step in ids:
            if step == "scrape":
                done = stage != "scrape" or i < index
                now = stage == "scrape" and i == index
            elif step == "names":
                done = stage == "rest" or (stage == "names" and i < index)
                now = stage == "names" and i == index
            else:
                pos = rest.index(step)
                done = stage == "rest" and (i < index or (i == index and pos < step_at))
                now = stage == "rest" and i == index and pos == step_at
            state[step] = "done" if done else live if now else "pending"
        out.append({"number": i + 1, "steps": state})
    return {"start": group["start"] + 1, "end": group["end"] + 1, "sections": out,
            "names": {s: STEP_NAMES.get(s, s) for s in ids}}


def plan_view(job):
    plan = load_plan(job) or blank_plan()
    sections = plan.get("sections") or []
    index = plan.get("section_index", 0)
    return {
        "mode": plan.get("mode", "manual"),
        "has_file": bool(sections),
        "file_name": plan.get("file_name", ""),
        "rows": plan.get("rows", 0),
        "sections": sections,
        "section_index": index,
        "current": sections[index] if 0 <= index < len(sections) else None,
        "status": plan.get("status", "idle"),
        "message": plan.get("message", ""),
        "steps": plan.get("steps") or [],
        "step_index": plan.get("step_index", 0),
        "phase": plan.get("phase", "sections"),
        "hold": plan.get("hold", ""),
        "min_qty": plan.get("min_qty", MIN_QTY_DEFAULT),
        "qty_dropped": plan.get("qty_dropped", 0),
        "group_size": int(plan.get("group_size") or 1),
        "round": group_round_view(plan),
        "group": ({"start": plan["group"]["start"] + 1, "end": plan["group"]["end"] + 1,
                   "stage": plan["group"].get("stage"),
                   "stage_name": GROUP_STAGE_NAMES.get(plan["group"].get("stage"), "")}
                  if plan.get("group") else None),
    }


def write_section(path, header, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(["" if cell is None else cell for cell in header])
    for row in rows:
        ws.append(list(row))
    wb.save(path)


def group_product_rows(header, data):
    keys = [header_key(cell) for cell in header]
    keyset = set(keys)
    if "sku" in keyset and "updated price" in keyset and any(key.startswith("image ") for key in keyset):
        return [("costway", data)]
    link_at = keys.index("link") if "link" in keyset else (1 if len(keys) > 1 else None)
    if link_at is None:
        raise HTTPException(400, "This file is not a Costway sheet and has no Link column.")
    buckets = {"ebay": [], "amazon": [], "other": []}
    for row in data:
        link = str(row[link_at] or "").lower() if link_at < len(row) else ""
        if "ebay." in link:
            buckets["ebay"].append(row)
        elif "amazon." in link or "amzn." in link:
            buckets["amazon"].append(row)
        else:
            buckets["other"].append(row)
    if buckets["other"] and not buckets["ebay"] and not buckets["amazon"]:
        raise HTTPException(400, "No Costway columns and no Amazon or eBay links were found.")
    if buckets["other"]:
        raise HTTPException(400, f"{len(buckets['other'])} rows have no Amazon or eBay link. Fix those rows, then upload again.")
    return [(source, buckets[source]) for source in ("ebay", "amazon") if buckets[source]]


def read_big_file(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        rows = [tuple(row) for row in wb.active.iter_rows(values_only=True)]
    finally:
        wb.close()
    if len(rows) < 2:
        raise HTTPException(400, "The file has no product rows.")
    header, data = rows[0], [row for row in rows[1:] if any(cell not in (None, "") for cell in row)]
    if not data:
        raise HTTPException(400, "The file has no product rows.")
    return header, data


def qty_filter(header, data, min_qty):
    """Rows whose QTY is more than min_qty, and how many were left out. No QTY column: every row is kept."""
    keys = [header_key(cell) for cell in header]
    at = next((keys.index(k) for k in ("qty", "quantity") if k in keys), None)
    if at is None or min_qty is None:
        return data, 0
    kept = []
    for row in data:
        try:
            qty = float(str(row[at]).strip()) if at < len(row) and row[at] not in (None, "") else 0
        except ValueError:
            qty = 0
        if qty > min_qty:
            kept.append(row)
    return kept, len(data) - len(kept)


def row_sku(header, row):
    keys = [header_key(cell) for cell in header]
    at = keys.index("sku") if "sku" in keys else 0
    return str(row[at] or "").strip() if at < len(row) else ""


def write_sections(dest, header, data, first_number=1):
    sections = []
    number = first_number - 1
    for source, chunk in group_product_rows(header, data):
        for start in range(0, len(chunk), SECTION_SIZE):
            part = chunk[start:start + SECTION_SIZE]
            number += 1
            name = f"section_{number:03d}_{source}.xlsx"
            write_section(dest / name, header, part)
            sections.append({"file": name, "source": source, "rows": len(part)})
    return sections


def split_big_file(path, dest, min_qty=MIN_QTY_DEFAULT):
    header, data = read_big_file(path)
    data, dropped = qty_filter(header, data, min_qty)
    if not data:
        raise HTTPException(400, f"No product has a QTY of more than {min_qty}.")
    dest.mkdir(parents=True, exist_ok=True)
    for old in dest.glob("*.xlsx"):
        old.unlink()
    return write_sections(dest, header, data), len(data), dropped


def place_section(job, plan):
    sections = plan.get("sections") or []
    index = plan.get("section_index", 0)
    if index >= len(sections):
        return False
    section = sections[index]
    src = auto_dir(job) / "sections" / section["file"]
    if not src.is_file():
        raise HTTPException(400, f"Section file {section['file']} is missing.")
    if busy_here(job, "scrape"):
        raise HTTPException(409, "Product Scrap is running. Wait until this 100 finishes.")
    clear_inputs(job, "scrape")
    shutil.copy2(src, bp(job, "scrape", "input") / src.name)
    STATE[job]["scrape"]["source"] = section["source"]
    save_status(job)
    source_name = {"ebay": "eBay", "amazon": "Amazon", "costway": "Costway"}.get(section["source"], section["source"])
    plan["message"] = (
        f"Section {index + 1} of {len(sections)} is in Product Scrap "
        f"({section['rows']} products, {source_name}). "
        f"Choose {source_name} when you click Run."
    )
    return True


def archive_scrape_output(job, plan):
    src = newest_scrape_output(job)
    if not src:
        return
    kept = auto_dir(job) / "kept"
    kept.mkdir(parents=True, exist_ok=True)
    number = plan.get("section_index", 0) + 1
    shutil.copy2(src, kept / f"section_{number:03d}_{src.name}")


def normalize_steps(raw):
    chosen = {}
    for item in raw or []:
        step_id = item.id if hasattr(item, "id") else item.get("id")
        mode = item.mode if hasattr(item, "mode") else item.get("mode", "auto")
        if step_id in STEP_ORDER and step_id not in chosen:
            chosen[step_id] = "manual" if mode == "manual" else "auto"
    if "seo" in chosen and "split" not in chosen:
        raise HTTPException(400, "Tick Split Sheets as well. SEO runs in batches of 10.")
    steps = [{"id": step_id, "mode": chosen[step_id]} for step_id in STEP_ORDER if step_id in chosen]
    if not steps:
        raise HTTPException(400, "Tick at least one step. Unticked steps are skipped.")
    return steps


def phase_steps(plan):
    bulk = bool(plan.get("sections"))
    if plan.get("phase") != "final":
        wanted = set(SECTION_IDS)
        if bulk:
            wanted.add("inventory")
    else:
        wanted = set(FINAL_IDS)
        if bulk:
            wanted.discard("inventory")
    steps = [step for step in (plan.get("steps") or []) if step.get("id") in wanted]
    group = plan.get("group") if plan.get("phase") != "final" else None
    if group:  # several sections together: Product Scrap for all, then Fix Image Names for all, then the rest
        stage = group.get("stage")
        if stage == "scrape":
            steps = [s for s in steps if s["id"] == "scrape"]
        elif stage == "names":
            steps = [s for s in steps if s["id"] == "names"]
        else:
            steps = [s for s in steps if s["id"] not in ("scrape", "names")]
    return steps


def section_folder(job, plan):
    number = plan.get("section_index", 0) + 1
    folder = auto_dir(job) / "output" / f"section_{number:03d}"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def section_skus(job, plan, index=None):
    sections = plan.get("sections") or []
    index = plan.get("section_index", 0) if index is None else index
    if index >= len(sections):
        return []
    path = auto_dir(job) / "sections" / sections[index]["file"]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        rows = wb.active.iter_rows(values_only=True)
        header = [header_key(cell) for cell in next(rows, [])]
        sku_at = header.index("sku") if "sku" in header else 0
        found = []
        for row in rows:
            if not row or sku_at >= len(row):
                continue
            sku = str(row[sku_at] or "").strip()
            if sku:
                found.append(sku)
        return found
    finally:
        wb.close()


def write_section_products(job, plan, dest, skus=None):
    """Copy this section's full SEO file, including image rows that have no SKU."""
    src = bp(job, "seo", "output") / "products_output.csv"
    if not src.is_file():
        return 0
    skus = set(skus if skus is not None else section_skus(job, plan))
    with src.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        fieldnames = reader.fieldnames or []
        sku_col = "SKU" if "SKU" in fieldnames else "Variant SKU" if "Variant SKU" in fieldnames else ""
        handle_col = "URL handle" if "URL handle" in fieldnames else "Handle" if "Handle" in fieldnames else ""
        rows = list(reader)
    handles = {
        (row.get(handle_col) or "").strip()
        for row in rows
        if handle_col and sku_col and (row.get(sku_col) or "").strip() in skus and (row.get(handle_col) or "").strip()
    }
    kept = [
        row for row in rows
        if (sku_col and (row.get(sku_col) or "").strip() in skus)
        or (handle_col and (row.get(handle_col) or "").strip() in handles)
    ]
    dest.parent.mkdir(parents=True, exist_ok=True)
    with dest.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(kept)
    return len({(row.get(sku_col) or "").strip() for row in kept if sku_col and (row.get(sku_col) or "").strip()})


def prepare_section_inventory(job, plan):
    clear_inputs(job, "inventory")
    count = write_section_products(job, plan, bp(job, "inventory", "input") / "products_output.csv")
    if not count:
        raise HTTPException(400, "SEO has not saved this section's products yet.")
    return count


def sku_folder_name(sku):
    return re.sub(r'[<>:"/\\|?*\s]+', "_", str(sku)).strip("._") or "NO_SKU"


def is_junction(path):
    if not path.exists():
        return False
    attrs = ctypes.windll.kernel32.GetFileAttributesW(str(path))
    return attrs != -1 and bool(attrs & 0x400)


def make_junction(link, target):
    if link.exists():
        return is_junction(link)
    link.parent.mkdir(parents=True, exist_ok=True)
    result = subprocess.run(["cmd", "/c", "mklink", "/J", str(link), str(target)], capture_output=True, text=True)
    return result.returncode == 0


def place_sku_images(flat, section_dir):
    """Keep the real image folder inside the section. Leave a shortcut at the old path."""
    if section_dir.exists() and not is_junction(section_dir):
        if not flat.exists():
            make_junction(flat, section_dir)
        return True
    if not flat.is_dir() or is_junction(flat):
        return section_dir.exists() and not is_junction(section_dir)
    section_dir.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(flat), str(section_dir))
    if not make_junction(flat, section_dir):
        shutil.move(str(section_dir), str(flat))
        return False
    return True


def link_section_images(job, folder, skus):
    linked = {"scraped": 0, "seo": 0}
    for sku in skus:
        name = sku_folder_name(sku)
        if place_sku_images(img_dir(job, "scraped") / name, folder / "1_scraped" / name):
            linked["scraped"] += 1
        if place_sku_images(img_dir(job, "seo") / name, folder / "2_seo_renamed" / name):
            linked["seo"] += 1
    return linked


def section_batches_dir(job, plan=None):
    plan = plan if plan is not None else load_plan(job)
    if not plan or not plan.get("sections") or plan.get("phase") == "final":
        return None
    index = plan.get("section_index", 0)
    if index >= len(plan["sections"]):
        return None
    return auto_dir(job) / "output" / f"section_{index + 1:03d}" / "batches"


def save_section_batches(job, plan):
    """Copy this section's split files into its folder as soon as Split finishes."""
    dest = section_batches_dir(job, plan)
    sources = sorted(bp(job, "split", "output").glob("batch*.xlsx"))
    if dest is None or not sources:
        return 0
    dest.mkdir(parents=True, exist_ok=True)
    for old in dest.glob("batch*.xlsx"):
        old.unlink()
    for src in sources:
        shutil.copy2(src, dest / src.name)
    return len(sources)


def save_section_bundle(job, plan):
    """Keep this 100's files in its own folder before the next 100 replaces the working copies."""
    folder = section_folder(job, plan)
    src = newest_scrape_output(job)
    dest = folder / "output.xlsx"
    # the newest scrape output can already be this section's own file: copying it onto itself fails (WinError 32)
    if src and src.resolve() != dest.resolve():
        shutil.copy2(src, dest)
    save_section_batches(job, plan)
    write_section_products(job, plan, folder / "products_output.csv")
    linked = link_section_images(job, folder, section_skus(job, plan))
    add_log(job, "scrape", f"Section images are in this section folder: scraped {linked['scraped']}, SEO {linked['seo']}.")
    if any(step.get("id") == "inventory" for step in plan.get("steps") or []):
        stock = bp(job, "inventory", "output") / "Stock Update File.csv"
        if stock.is_file():
            shutil.copy2(stock, folder / "Stock Update File.csv")
    archive_scrape_output(job, plan)
    number = plan.get("section_index", 0) + 1
    # the next section must start with an empty output.xlsx: Costway keeps every row it finds there,
    # so this section's 100 would be carried into the next one (it is saved in the section folder and kept\)
    working = bp(job, "scrape", "output") / "output.xlsx"
    if working.is_file() and (folder / "output.xlsx").is_file() and working.resolve() != (folder / "output.xlsx").resolve():
        working.unlink()
        add_log(job, "scrape", f"Section {number}: output.xlsx cleared for the next section (a copy is in {folder.name}).")
    add_log(job, "scrape", f"Section {number} files saved in {folder}")
    return folder


def trim_scrape_output(job, plan):
    """Auto: keep only this section's products in output.xlsx (rows of an earlier section are dropped)."""
    path = bp(job, "scrape", "output") / "output.xlsx"
    if not path.is_file():
        return 0
    want = set(section_skus(job, plan))
    if not want:
        return 0
    wb = openpyxl.load_workbook(path)
    try:
        ws = wb.active
        header = [header_key(c.value) for c in ws[1]]
        if "sku" not in header:
            return 0
        col = header.index("sku") + 1
        drop = [r for r in range(2, ws.max_row + 1)
                if str(ws.cell(r, col).value or "").strip() and str(ws.cell(r, col).value).strip() not in want]
        for r in reversed(drop):
            ws.delete_rows(r)
        if drop:
            wb.save(path)
        return len(drop)
    finally:
        wb.close()


def current_auto_step(plan):
    steps = phase_steps(plan)
    index = plan.get("step_index", 0)
    return steps[index]["id"] if index < len(steps) else None


def current_auto_mode(plan):
    steps = phase_steps(plan)
    index = plan.get("step_index", 0)
    return steps[index]["mode"] if index < len(steps) else None


def prepare_reviews_input(job):
    src = bp(job, "seo", "output") / "products_output.csv"
    if not src.is_file():
        raise HTTPException(400, "SEO has not saved a product file yet.")
    folder = review_paths(job)["input"]
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.iterdir():
        if old.is_file():
            old.unlink()
    dest = folder / src.name
    shutil.copy2(src, dest)
    remember_review_input(job, dest)
    _pending_cache["sig"] = None
    _pending_cache["data"] = None
    return dest


def prepare_auto_step(job, plan, step):
    if step == "scrape":
        place_section(job, plan)
        return plan["sections"][plan["section_index"]]["source"]
    if step == "reviewwrite":
        if not (bp(job, "seo", "output") / "products_output.csv").is_file():
            raise HTTPException(400, "SEO has not saved a product file yet.")
        return ""
    if step == "reviews":
        prepare_reviews_input(job)
        return ""
    if step == "inventory" and plan.get("sections"):
        prepare_section_inventory(job, plan)
        return ""
    if step == "names" and plan.get("group") and plan.get("phase") != "final":
        prepare_group_names(job, plan)
        group = plan["group"]
        plan["message"] = (f"Sections {group['start'] + 1} to {group['end'] + 1}: run Fix Image Names once - it does "
                           f"section {plan['section_index'] + 1} first, then the next ones by itself up to section "
                           f"{group['end'] + 1}.")
        return ""
    use_previous(job, step)
    return ""


def step_where(plan):
    if plan.get("phase") == "final":
        return ""
    total = len(plan.get("sections") or [])
    return f" on section {plan.get('section_index', 0) + 1} of {total}"


def pause_plan(job, plan, detail):
    plan["status"] = "paused"
    plan["message"] = f"Auto paused: {detail}"
    save_plan(job, plan)


def xlsx_sku_set(path):
    """Every SKU in an xlsx (its Products sheet, else the first sheet)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return set()
    try:
        ws = wb["Products"] if "Products" in wb.sheetnames else wb.active
        rows = ws.iter_rows(values_only=True)
        header = [header_key(cell) for cell in next(rows, [])]
        if "sku" not in header:
            return set()
        at = header.index("sku")
        return {str(r[at] or "").strip() for r in rows if r and at < len(r) and str(r[at] or "").strip()}
    finally:
        wb.close()


def csv_sku_set(path):
    if not path.is_file():
        return set()
    with path.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        col = "SKU" if "SKU" in (reader.fieldnames or []) else "Variant SKU"
        return {(row.get(col) or "").strip() for row in reader if (row.get(col) or "").strip()}


def section_names_fixed(job, index):
    """Fix Image Names for one section: True when every image in its 1_scraped folder is named <SKU>-<n>,
    False when one is not, None when the section has no image folders to look at."""
    folder = auto_dir(job) / "output" / f"section_{index + 1:03d}" / "1_scraped"
    if not folder.is_dir():
        return None
    dirs = [d for d in folder.iterdir() if d.is_dir()]
    if not dirs:
        return None
    for d in dirs:
        pattern = re.compile(re.escape(d.name) + r"-\d+", re.IGNORECASE)
        if any(f.is_file() and not pattern.fullmatch(f.stem) for f in d.iterdir()):
            return False
    return True


def section_step_done(job, plan, step, skus):
    """Auto only: is this step's work for the current section already saved? (Then Start/Resume skips it.)"""
    if not skus:
        return False, ""
    want = set(skus)
    st = STATE.get(job, {})
    ended = lambda b: (st.get(b) or {}).get("ended") or 0
    if step == "scrape":
        out = newest_scrape_output(job)
        have = xlsx_sku_set(out) if out else set()
        missing = len(want - have)
        return not missing, f"{len(want) - missing}/{len(want)} products in {out.name if out else 'no output.xlsx'}"
    if step == "names":
        # Split and SEO come after it: when they already have this section, the names were fixed
        later, why = section_step_done(job, plan, "split", skus)
        if later:
            return True, f"Split already has this section ({why})"
        fixed = section_names_fixed(job, plan.get("section_index", 0))
        if fixed is not None:
            # the section's own image folder tells it for sure (the bot's last run may be another section)
            return fixed, ("every image of this section has its SKU name" if fixed
                           else "images of this section still have their scraped names")
        out = newest_scrape_output(job)
        names = st.get("names") or {}
        ok = names.get("status") == "done" and out is not None and ended("names") >= out.stat().st_mtime - 60
        return ok, "image names were fixed after the last scrape" if ok else "image names not fixed after the last scrape"
    if step == "split":
        have = set()
        for f in bp(job, "split", "output").glob("batch*.xlsx"):
            have |= xlsx_sku_set(f)
        missing = len(want - have)
        return not missing, f"{len(want) - missing}/{len(want)} products in the batch files"
    if step == "seo":
        out = bp(job, "seo", "output")
        skipped = out / "skipped.txt"
        have = csv_sku_set(out / "products_output.csv")
        if skipped.is_file():
            have |= {l.strip().lstrip("﻿") for l in skipped.read_text(encoding="utf-8").splitlines() if l.strip()}
        missing = len(want - have)
        return not missing, f"{len(want) - missing}/{len(want)} products in products_output.csv (or skipped)"
    if step == "inventory":
        seo_ok, _ = section_step_done(job, plan, "seo", skus)
        if not seo_ok:
            return False, "SEO does not have this section yet"
        stock = bp(job, "inventory", "output") / "Stock Update File.csv"
        ok = ((st.get("inventory") or {}).get("status") == "done" and stock.is_file()
              and ended("inventory") >= ended("seo") and ended("seo") > 0)
        return ok, "stock file made after the last SEO run" if ok else "stock file not made after the last SEO run"
    return False, ""


def skip_done_steps(job, plan):
    """Start auto / Resume: look at what this section already has saved and skip the finished steps."""
    if plan.get("phase") == "final" or not plan.get("sections"):
        return
    steps = phase_steps(plan)
    try:
        skus = section_skus(job, plan)
    except Exception:
        return
    number = plan.get("section_index", 0) + 1
    while plan.get("step_index", 0) < len(steps):
        step = steps[plan["step_index"]]["id"]
        done, why = section_step_done(job, plan, step, skus)
        if not done:
            add_log(job, step, f"Auto, section {number}: {STEP_NAMES.get(step, step)} starts here ({why}).")
            return
        add_log(job, step, f"Auto, section {number}: {STEP_NAMES.get(step, step)} is already done ({why}) - skipped.")
        plan["step_index"] += 1
    save_plan(job, plan)


GROUP_MAX = 10
SECTION_BOTS = ("scrape", "names", "split", "seo", "inventory")
GROUP_STAGE_NAMES = {"scrape": "Product Scrap", "names": "Fix Image Names", "rest": "Split, SEO and Inventory"}


def reset_section_view(job, bots):
    """A new section starts: these steps show as not done yet on the dashboard (their logs stay)."""
    if job not in STATE:
        return
    for bot_id in bots:
        st = STATE[job].get(bot_id)
        if st is None or busy_here(job, bot_id) or st.get("status") in ("running", "stopping"):
            continue
        st.update(blank_state())
    save_status(job)


def maybe_start_group(job, plan):
    """At the start of a section: with 'Sections at a time' above 1, take that many sections together."""
    if plan.get("phase") == "final" or plan.get("group") or plan.get("step_index", 0) != 0:
        return
    size = max(1, min(GROUP_MAX, int(plan.get("group_size") or 1)))
    if size < 2 or not any(s.get("id") == "scrape" for s in plan.get("steps") or []):
        return
    start = plan.get("section_index", 0)
    end = min(start + size - 1, len(plan.get("sections") or []) - 1)
    if end <= start:
        return
    plan["group"] = {"start": start, "end": end, "stage": "scrape"}
    reset_section_view(job, ["names", "split", "seo", "inventory"])  # the cards show this round, not the last one
    add_log(job, "scrape", f"Auto: sections {start + 1} to {end + 1} together - Product Scrap for all of them, then "
                           f"Fix Image Names for all, then Split, SEO and Inventory section by section.")


def keep_scrape_output(job, plan):
    """Group, after a section's Product Scrap: keep its output.xlsx in the section folder and empty the working
    copy, so the next section's scrape starts clean (Costway keeps every row it finds in output.xlsx)."""
    working = bp(job, "scrape", "output") / "output.xlsx"
    number = plan.get("section_index", 0) + 1
    if not working.is_file():
        return
    folder = section_folder(job, plan)
    shutil.copy2(working, folder / "output.xlsx")
    kept = auto_dir(job) / "kept"
    kept.mkdir(parents=True, exist_ok=True)
    shutil.copy2(working, kept / f"section_{number:03d}_output.xlsx")
    working.unlink()
    add_log(job, "scrape", f"Section {number}: output.xlsx kept in {folder.name}; the working copy is emptied for "
                           f"the next section.")


def prepare_group_names(job, plan):
    """Fix Image Names for one section of a group: that section's SKU list, its own image folder (bot_env)."""
    sections = plan.get("sections") or []
    src = auto_dir(job) / "sections" / sections[plan.get("section_index", 0)]["file"]
    clear_inputs(job, "names")
    shutil.copy2(src, bp(job, "names", "input") / src.name)


def group_next(job, plan):
    """The steps of this section's stage are done: move inside the group (or end it)."""
    group = plan["group"]
    index = plan.get("section_index", 0)
    stage = group.get("stage")
    if stage == "scrape":
        keep_scrape_output(job, plan)
        if index < group["end"]:
            plan["section_index"] = index + 1
            reset_section_view(job, ["scrape"])
        else:
            group["stage"] = "names"
            plan["section_index"] = group["start"]
            reset_section_view(job, ["names"])
    elif stage == "names":
        # every section of the round needs its names fixed, not only the one this run did
        todo = [i for i in range(group["start"], group["end"] + 1) if section_names_fixed(job, i) is False]
        if todo:
            plan["section_index"] = todo[0]
            add_log(job, "names", f"Auto: Fix Image Names still has to do section(s) "
                                  f"{', '.join(str(i + 1) for i in todo)} - it goes on with section {todo[0] + 1}.")
        else:
            group["stage"] = "rest"
            plan["section_index"] = group["start"]
            reset_section_view(job, ["split", "seo", "inventory"])
    else:
        saved = save_section_bundle(job, plan)
        plan["message"] = f"Section files saved in {saved.name}."
        plan["section_index"] = index + 1
        if index < group["end"]:
            reset_section_view(job, ["split", "seo", "inventory"])
        else:
            plan.pop("group", None)
            add_log(job, "scrape", f"Auto: sections {group['start'] + 1} to {group['end'] + 1} are finished.")
            reset_section_view(job, SECTION_BOTS)
            if plan["section_index"] < len(plan.get("sections") or []):
                # the round is over: wait so the person can choose how many sections the next round takes
                plan["step_index"] = 0
                plan["status"] = "paused"
                plan["hold"] = "group"
                plan["message"] = (f"Sections {group['start'] + 1} to {group['end'] + 1} are finished. Choose "
                                   f"'Sections at a time' for the next round, then click Resume.")
                save_plan(job, plan)
                return "paused"
    plan["step_index"] = 0
    if plan["section_index"] >= len(plan.get("sections") or []):
        plan.pop("group", None)
        plan["phase"] = "final"
    save_plan(job, plan)


def start_current(job, plan):
    if plan.get("phase") != "final":
        maybe_start_group(job, plan)
        steps = phase_steps(plan)
        if plan.get("group") and plan.get("step_index", 0) >= len(steps):
            if group_next(job, plan) == "paused":
                return
            return start_current(job, plan)
        if not steps or plan.get("step_index", 0) >= len(steps):
            if steps and plan.get("step_index", 0) >= len(steps):
                saved = save_section_bundle(job, plan)
                plan["section_index"] = plan.get("section_index", 0) + 1
                plan["message"] = f"Section files saved in {saved.name}."
                reset_section_view(job, SECTION_BOTS)
            plan["step_index"] = 0
            if not steps or plan["section_index"] >= len(plan.get("sections") or []):
                plan["phase"] = "final"
            save_plan(job, plan)
            if plan.get("phase") != "final":
                return start_current(job, plan)
    step = current_auto_step(plan)
    if not step:
        plan["status"] = "done"
        plan["hold"] = ""
        plan["message"] = "Auto finished every ticked step."
        save_plan(job, plan)
        return
    if current_auto_mode(plan) == "manual":
        prepare_auto_step(job, plan, step)
        note = plan.get("message") or ""
        plan["status"] = "waiting_manual"
        plan["hold"] = "manual"
        plan["message"] = f"{STEP_NAMES[step]} is Manual. Do this step yourself, then click Continue. {note}".strip()
        save_plan(job, plan)
        return
    if step == "reviews":
        begin_random_reviews(job, plan)
        return
    if step in SIDE_BOTS and busy_here(job, step):
        plan["status"] = "running"
        plan["hold"] = ""
        plan["message"] = f"{STEP_NAMES[step]} is already running. Auto moves on when it finishes."
        save_plan(job, plan)
        return
    source = prepare_auto_step(job, plan, step)
    err = check_ready(job, step)
    if err:
        if step == "reviewwrite" and "already has a reviews folder" in err:
            plan["step_index"] = plan.get("step_index", 0) + 1
            plan["message"] = "Review writing skipped. Every type already has a folder."
            save_plan(job, plan)
            return start_current(job, plan)
        raise HTTPException(400, err)
    plan["status"] = "running"
    plan["hold"] = ""
    plan["message"] = f"Auto is running {STEP_NAMES.get(step, step)}{step_where(plan)}."
    save_plan(job, plan)
    start_bot(job, step, "run", source)


def skip_seo_product(job, sku):
    path = bp(job, "seo", "output") / "skipped.txt"
    path.parent.mkdir(parents=True, exist_ok=True)
    existing = []
    if path.is_file():
        existing = [line.strip() for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]
    if sku not in existing:
        existing.append(sku)
        path.write_text("\n".join(existing) + "\n", encoding="utf-8")


def user_halted(message):
    """True when a person stopped the bot or closed its window. That must not start anything again."""
    text = (message or "").lower()
    return text.startswith("stopped by you") or "window was closed" in text


def kill_bot_browsers():
    """Close only the Chrome windows this project opened for the bots."""
    script = (
        "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | "
        "Where-Object { $c = $_.CommandLine; $c -and ("
        "$c -like '*browser_profiles\\claude*' -or "
        "$c -like '*browser_profiles\\ebay*' -or "
        "$c -like '*browser_profiles\\amazon*' -or "
        "$c -like '*browser_profiles\\shopify*' -or "
        "$c -like '*5_image_change\\bot_data\\chrome-profile*'"
        ") } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", script], capture_output=True)


def halt_job(job, plan, message):
    """Pause auto and mark every running bot in this job so nothing starts itself."""
    plan["status"] = "paused"
    plan["user_stopped"] = True
    plan["message"] = message
    save_plan(job, plan)
    running = [(bot_id, info) for bot_id, info in list(PROCS.items()) if info["job"] == job]
    if job in STATE:
        for bot_id, _info in running:
            if bot_id in STATE[job]:
                STATE[job][bot_id]["status"] = "stopping"
        save_status(job)
    return running


def kill_running(running):
    for _bot_id, info in running:
        subprocess.run(["taskkill", "/PID", str(info["proc"].pid), "/T", "/F"], capture_output=True)
    kill_bot_browsers()


def resume_seo_itself(job, plan):
    """Resume SEO without waiting for the button. After 3 tries on one product, leave it and continue."""
    if plan.get("user_stopped") or plan.get("status") == "paused":
        return False
    message = STATE[job]["seo"].get("message") or ""
    if user_halted(message):
        return False
    progress = STATE[job]["seo"].get("progress") or {}
    sku = (progress.get("next") or progress.get("item") or "").strip()
    retries = plan.setdefault("seo_retries", {})
    count = retries.get(sku, 0) + 1
    if count > 3 and re.search(r"new chat|nothing was sent", message, re.I):
        return False  # Claude Desktop could not open a chat: the product is fine, so do not skip it
    if sku and count > 3:
        skip_seo_product(job, sku)
        retries.pop(sku, None)
        note = f"SEO left {sku} after 3 resumes and is continuing with the next product."
    elif count > 3:
        return False
    else:
        retries[sku] = count
        where = f" on {sku}" if sku else ""
        note = f"SEO stopped{where}. Auto is resuming ({count}/3)."
    plan["status"] = "running"
    plan["message"] = note
    save_plan(job, plan)
    add_log(job, "seo", note)
    try:
        start_bot(job, "seo", "run")
    except Exception as error:
        pause_plan(job, plan, getattr(error, "detail", None) or str(error))
    return True


def resume_scrape_itself(job, plan):
    """Product Scrap stopped by itself (a crash, a lost connection): start it again, up to 3 times in a row.
    It continues where it stopped - products already in output.xlsx and images already on disk are kept."""
    if plan.get("user_stopped") or plan.get("status") == "paused":
        return False
    if user_halted(STATE[job]["scrape"].get("message") or ""):
        return False
    count = plan.get("scrape_retries", 0) + 1
    if count > 3:
        return False
    plan["scrape_retries"] = count
    plan["status"] = "running"
    plan["message"] = f"Product Scrap stopped{step_where(plan)}. Auto is starting it again ({count}/3) from where it stopped."
    save_plan(job, plan)
    add_log(job, "scrape", plan["message"])
    try:
        start_bot(job, "scrape", "run", (plan.get("sections") or [{}])[plan.get("section_index", 0)].get("source", ""))
    except Exception as error:
        pause_plan(job, plan, getattr(error, "detail", None) or str(error))
    return True


def advance_auto(job, bot_id, status):
    with LOCK:
        plan = load_plan(job)
        if not plan or plan.get("mode") != "auto":
            return
        if plan.get("status") == "waiting_manual":
            if bot_id == current_auto_step(plan) and status == "done":
                group = plan.get("group")
                if bot_id == "names" and group and group.get("stage") == "names" \
                        and plan.get("section_index", 0) < group["end"]:
                    # one click does the whole group: the next section's images, in their own folder
                    done_no = plan["section_index"] + 1
                    plan["section_index"] = done_no
                    try:
                        prepare_group_names(job, plan)
                        plan["message"] = (f"Fix Image Names: section {done_no} done, now section {done_no + 1} "
                                           f"(up to section {group['end'] + 1}).")
                        save_plan(job, plan)
                        add_log(job, "names", plan["message"])
                        start_bot(job, "names", "run")
                    except Exception as error:
                        plan["message"] = (f"Fix Image Names could not start for section {done_no + 1}: "
                                           f"{getattr(error, 'detail', None) or error}. Run it again for this section.")
                        save_plan(job, plan)
                    return
                if bot_id == "names" and group and group.get("stage") == "names":
                    plan["message"] = (f"Fix Image Names finished for sections {group['start'] + 1} to "
                                       f"{group['end'] + 1}. Check them, then click Continue.")
                else:
                    plan["message"] = f"{STEP_NAMES.get(bot_id, bot_id)} finished. Click Continue."
                save_plan(job, plan)
            return
        if plan.get("status") == "running" and status != "done":
            message = (STATE[job].get(bot_id) or {}).get("message") or ""
            if user_halted(message):
                running = halt_job(job, plan, "Stopped. Nothing will start again until you click Resume.")
                kill_running(running)
                return
        if plan.get("status") != "running" or bot_id != current_auto_step(plan):
            return
        if status != "done":
            if bot_id == "seo" and resume_seo_itself(job, plan):
                return
            if bot_id == "scrape" and resume_scrape_itself(job, plan):
                return
            plan["status"] = "paused"
            plan["message"] = (
                f"{STEP_NAMES.get(bot_id, bot_id)} stopped. Resume continues this same step from the last saved product."
            )
            save_plan(job, plan)
            return
        if bot_id == "seo":
            plan.pop("seo_retries", None)
        if bot_id == "scrape":
            plan.pop("scrape_retries", None)
        if bot_id == "scrape" and plan.get("sections") and plan.get("phase") != "final":
            try:
                dropped = trim_scrape_output(job, plan)
                if dropped:
                    add_log(job, "scrape", f"Section {plan.get('section_index', 0) + 1}: {dropped} products of an "
                                           f"earlier section removed from output.xlsx")
            except Exception as error:
                add_log(job, "scrape", f"Could not clean output.xlsx: {error}")
        if bot_id == "split":
            count = save_section_batches(job, plan)
            if count:
                add_log(job, "split", f"Section {plan.get('section_index', 0) + 1}: {count} batch files saved in the section folder.")
        if bot_id == "reviewwrite" and missing_review_types(job):
            # started early, before later sections added new types
            plan["message"] = "Review writing is starting again for types added by later sections."
            save_plan(job, plan)
            try:
                start_bot(job, "reviewwrite", "run")
            except Exception as error:
                pause_plan(job, plan, getattr(error, "detail", None) or str(error))
            return
        plan["step_index"] = plan.get("step_index", 0) + 1
        save_plan(job, plan)
        try:
            start_current(job, plan)
        except Exception as error:
            pause_plan(job, plan, getattr(error, "detail", None) or str(error))


@app.get("/api/state")
def api_state(job: str = ""):
    with LOCK:
        job = job or get_active()
        job_dir(job)
        if job not in STATE:
            load_job(job)
        jobs = [{**j, "active": j["name"] == job, "summary": job_summary(j["name"]),
                 "running": [b for b, p in PROCS.items() if p["job"] == j["name"]]} for j in list_jobs()]
        return {"root": str(ROOT), "job": job, "job_dir": str(job_dir(job)), "now": time.time(),
                "jobs": jobs, "bots": [bot_view(job, k) for k in BOTS],
                "sku": sku_info(job),
                "reviews_pending": reviews_pending_cached(job),
                "rating_plan": str(review_paths(job)["plan"]),
                "reviews_output": reviews_output_info(job),
                "reviews_run": review_run_view(job),
                "auto": plan_view(job),
                "master": master_info()}


class JobBody(BaseModel):
    name: str = ""


@app.post("/api/jobs")
def api_create_job(body: JobBody):
    with LOCK:
        name = create_job(body.name)
    return {"message": f"New job '{name}' created. Previous jobs are kept and can be opened from the job list.",
            "job": name}


@app.post("/api/jobs/activate")
def api_activate_job(body: JobBody):
    with LOCK:
        job_dir(body.name)
        if body.name not in STATE:
            load_job(body.name)
        set_active(body.name)
    return {"message": f"Switched to job '{body.name}'.", "job": body.name}


class ModeBody(BaseModel):
    mode: str = "manual"


class StepChoice(BaseModel):
    id: str
    mode: str = "auto"


class AutoBody(BaseModel):
    steps: list[StepChoice] = []


@app.post("/api/jobs/{job}/auto/mode")
def api_auto_mode(job: str, body: ModeBody):
    if body.mode not in ("manual", "auto"):
        raise HTTPException(400, "Choose Manual or Auto.")
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job) or blank_plan()
        if plan.get("status") == "running" and body.mode != "auto":
            raise HTTPException(400, "Pause auto before switching to Manual.")
        if body.mode == "manual" and plan.get("status") == "waiting_manual":
            plan["status"] = "paused"
            plan["hold"] = ""
            plan["message"] = "Switched to Manual. The cycle is paused."
        plan["mode"] = body.mode
        save_plan(job, plan)
    return {"mode": body.mode}


@app.post("/api/jobs/{job}/auto/upload")
async def api_auto_upload(job: str, file: UploadFile = File(...), min_qty: int = Form(MIN_QTY_DEFAULT)):
    job_dir(job)
    if min_qty < 0:
        raise HTTPException(400, "Minimum QTY cannot be below 0.")
    name = Path(file.filename or "upload.xlsx").name
    if Path(name).suffix.lower() != ".xlsx":
        raise HTTPException(400, "Upload an Excel file (.xlsx).")
    with LOCK:
        if job not in STATE:
            load_job(job)
        if any(info["job"] == job for info in PROCS.values()):
            raise HTTPException(409, "Wait until the running step finishes, then upload the big file.")
    stored = auto_dir(job) / "upload.xlsx"
    with open(stored, "wb") as out:
        shutil.copyfileobj(file.file, out)
    sections, rows, dropped = split_big_file(stored, auto_dir(job) / "sections", min_qty)
    with LOCK:
        old = load_plan(job) or blank_plan()
        plan = blank_plan(old.get("mode", "manual"))
        plan.update(status="ready", file_name=name, rows=rows, sections=sections, min_qty=min_qty, qty_dropped=dropped)
        place_section(job, plan)
        plan["message"] = (
            f"Split {rows} products into {len(sections)} sections of up to {SECTION_SIZE}"
            + (f" ({dropped} products with QTY {min_qty} or less left out)" if dropped else "") + ". "
            + plan["message"]
            + " Manual and Auto both use these sections."
        )
        save_plan(job, plan)
    return {"message": plan["message"], "sections": len(sections), "rows": rows}


class MinQtyBody(BaseModel):
    min_qty: int = MIN_QTY_DEFAULT


def filter_xlsx_rows(path, drop):
    """Remove the rows of these SKUs from an Excel file (first sheet). Returns how many were removed."""
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    header = [cell.value for cell in ws[1]]
    keys = [header_key(cell) for cell in header]
    at = keys.index("sku") if "sku" in keys else 0
    gone = [r for r in range(ws.max_row, 1, -1) if str(ws.cell(r, at + 1).value or "").strip() in drop]
    for r in gone:
        ws.delete_rows(r)
    if gone:
        wb.save(path)
    wb.close()
    return len(gone)


@app.post("/api/jobs/{job}/auto/min_qty")
def api_auto_min_qty(job: str, body: MinQtyBody):
    """Use a new minimum QTY: the sections after this one are made again from the big file, and this
    section loses its low-QTY products as long as its SEO has not started."""
    if body.min_qty < 0:
        raise HTTPException(400, "Minimum QTY cannot be below 0.")
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job)
        if not plan or not plan.get("sections"):
            raise HTTPException(400, "Upload a big file first.")
        stored = auto_dir(job) / "upload.xlsx"
        if not stored.is_file():
            raise HTTPException(400, "The big file (upload.xlsx) is missing. Upload it again.")
        header, data = read_big_file(stored)
        folder = auto_dir(job) / "sections"
        sections = plan["sections"]
        index = min(plan.get("section_index", 0), len(sections) - 1)
        used = set()
        for i in range(index + 1):
            used.update(section_skus(job, plan, i))
        kept, _ = qty_filter(header, data, body.min_qty)
        ok = {row_sku(header, row) for row in kept}
        notes = []
        step = current_auto_step(plan) if plan.get("phase") != "final" else None
        if plan.get("phase") != "final" and step in (None, "scrape", "names") and not busy_here(job, "scrape"):
            low = {sku for sku in section_skus(job, plan, index) if sku and sku not in ok}
            if low:
                filter_xlsx_rows(folder / sections[index]["file"], low)
                for p in bp(job, "scrape", "input").glob("*.xlsx"):
                    filter_xlsx_rows(p, low)
                out = newest_scrape_output(job)
                if out:
                    filter_xlsx_rows(out, low)
                sections[index]["rows"] = len(section_skus(job, plan, index))
                notes.append(f"section {index + 1}: {len(low)} products with QTY {body.min_qty} or less removed "
                             f"({', '.join(sorted(low))})")
        rest = [row for row in kept if row_sku(header, row) not in used]
        for later in sections[index + 1:]:
            p = folder / later["file"]
            if p.is_file():
                p.unlink()
        new = write_sections(folder, header, rest, index + 2) if rest else []
        plan["sections"] = sections[:index + 1] + new
        plan["min_qty"] = body.min_qty
        plan["qty_dropped"] = len(data) - len(kept)
        plan["rows"] = sum(s["rows"] for s in plan["sections"])
        notes.append(f"sections {index + 2} to {len(plan['sections'])} made again with {len(rest)} products "
                     f"that have a QTY of more than {body.min_qty}")
        plan["message"] = "Minimum QTY " + str(body.min_qty) + ": " + "; ".join(notes) + "."
        save_plan(job, plan)
    return {"message": plan["message"], "sections": len(plan["sections"])}


class GroupBody(BaseModel):
    size: int = 1


@app.post("/api/jobs/{job}/auto/group")
def api_auto_group(job: str, body: GroupBody):
    """How many sections Auto takes together from the next section on (1 = one at a time, as before)."""
    size = max(1, min(GROUP_MAX, int(body.size or 1)))
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job)
        if not plan or not plan.get("sections"):
            raise HTTPException(400, "Upload a big file first.")
        plan["group_size"] = size
        group = plan.get("group")
        msg = (f"Auto takes {size} sections together" if size > 1 else "Auto takes one section at a time") + \
              " from the next section."
        if group:
            msg += f" Sections {group['start'] + 1} to {group['end'] + 1} now in progress finish first."
        save_plan(job, plan)
    return {"message": msg, "group_size": size}


@app.post("/api/jobs/{job}/auto/next")
def api_auto_next(job: str):
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job)
        if not plan or not plan.get("sections"):
            raise HTTPException(400, "Upload a big file first.")
        if plan.get("status") in ("running", "waiting_manual"):
            raise HTTPException(409, "Auto is in progress. Pause it before loading the next 100.")
        if any(info["job"] == job for info in PROCS.values()):
            raise HTTPException(409, "A step is still running. Wait until it finishes.")
        if plan.get("section_index", 0) + 1 >= len(plan["sections"]):
            raise HTTPException(400, "This is already the last section.")
        if plan.get("group"):
            raise HTTPException(409, "Auto is working on several sections together. Let it finish them first.")
        saved = save_section_bundle(job, plan)
        plan["section_index"] += 1
        reset_section_view(job, SECTION_BOTS)
        plan["step_index"] = 0
        plan["phase"] = "sections"
        plan["status"] = "ready"
        place_section(job, plan)
        plan["message"] += f" Previous section files are in {saved.name}."
        save_plan(job, plan)
    return {"message": plan["message"]}


@app.post("/api/jobs/{job}/auto/start")
def api_auto_start(job: str, body: AutoBody):
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job)
        if not plan or not plan.get("sections"):
            raise HTTPException(400, "Upload the big file first. It is split into 100s in Manual and Auto.")
        if plan.get("mode") != "auto":
            raise HTTPException(400, "Select Auto at the top. Manual stays on Run for each step.")
        if plan.get("status") in ("running", "waiting_manual") or any(PROCS):
            raise HTTPException(409, "Auto is already in progress.")
        if review_run_view(job).get("status") == "running":
            raise HTTPException(409, "Reviews are already being allocated.")
        steps = normalize_steps(body.steps)
        plan["steps"] = steps
        plan["step_index"] = 0
        plan["hold"] = ""
        plan["phase"] = "sections" if any(step["id"] in SECTION_IDS for step in steps) else "final"
        plan.pop("user_stopped", None)
        plan["status"] = "running"
        skip_done_steps(job, plan)
        save_plan(job, plan)
        try:
            start_current(job, plan)
        except Exception as error:
            pause_plan(job, plan, getattr(error, "detail", None) or str(error))
            raise
    return {"message": plan["message"]}


@app.post("/api/jobs/{job}/auto/resume")
def api_auto_resume(job: str):
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job)
        if not plan or not plan.get("sections"):
            raise HTTPException(400, "Upload a big file first.")
        nothing_running = not any(info["job"] == job and b not in SIDE_BOTS for b, info in PROCS.items()) \
            and review_run_view(job).get("status") != "running"
        if plan.get("status") == "running" and not nothing_running:
            raise HTTPException(400, "Auto is already running.")
        # "running" with no bot running: the dashboard was restarted (or the PC slept) in the middle of a step.
        # Resume starts that step again from its last saved product.
        if plan.get("status") == "waiting_manual":
            raise HTTPException(400, "This step is Manual. Finish it, then click Continue.")
        if plan.get("status") == "done":
            raise HTTPException(400, "Auto already finished the ticked steps.")
        if not plan.get("steps"):
            raise HTTPException(400, "Click Start auto once so the ticked steps are saved.")
        if any(b not in SIDE_BOTS for b in PROCS) or review_run_view(job).get("status") == "running":
            raise HTTPException(409, "A step is already running.")
        plan.pop("user_stopped", None)
        plan["mode"] = "auto"
        plan["status"] = "running"
        skip_done_steps(job, plan)
        save_plan(job, plan)
        try:
            start_current(job, plan)
        except Exception as error:
            pause_plan(job, plan, getattr(error, "detail", None) or str(error))
            raise
    return {"message": plan["message"]}


@app.post("/api/jobs/{job}/auto/stop")
def api_auto_stop(job: str):
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job) or blank_plan()
        running = halt_job(job, plan, "Stopped. Nothing will start again until you click Resume.")
    kill_running(running)
    return {"message": plan["message"]}


@app.post("/api/jobs/{job}/auto/continue")
def api_auto_continue(job: str):
    with LOCK:
        job_dir(job)
        if job not in STATE:
            load_job(job)
        plan = load_plan(job)
        if not plan or plan.get("status") != "waiting_manual":
            raise HTTPException(400, "Continue is for a step that was set to Manual.")
        if any(info["job"] == job and b not in SIDE_BOTS for b, info in PROCS.items()) \
                or review_run_view(job).get("status") == "running":
            raise HTTPException(409, "Wait until this step finishes, then click Continue.")
        group = plan.get("group")
        if group and group.get("stage") == "names" and current_auto_step(plan) == "names":
            names = STATE[job].get("names") or {}
            if plan.get("section_index", 0) < group["end"] or names.get("status") != "done":
                raise HTTPException(409, f"Fix Image Names has not finished every section yet (it is on section "
                                         f"{plan.get('section_index', 0) + 1} of {group['start'] + 1} to "
                                         f"{group['end'] + 1}). Run it, then click Continue when all are done.")
        plan["hold"] = ""
        plan["step_index"] = plan.get("step_index", 0) + 1
        plan["status"] = "running"
        plan["mode"] = "auto"
        save_plan(job, plan)
        try:
            start_current(job, plan)
        except Exception as error:
            pause_plan(job, plan, getattr(error, "detail", None) or str(error))
            raise
    return {"message": plan["message"]}


def check_bot(job, bot_id):
    if bot_id not in BOTS:
        raise HTTPException(404, "Unknown bot.")
    job_dir(job)


def busy_here(job, bot_id):
    return PROCS.get(bot_id, {}).get("job") == job


@app.post("/api/jobs/{job}/bots/{bot_id}/upload")
async def api_upload(job: str, bot_id: str, files: list[UploadFile] = File(...)):
    check_bot(job, bot_id)
    b = BOTS[bot_id]
    if busy_here(job, bot_id):
        raise HTTPException(409, "The bot is running. Upload again after it has finished or been stopped.")
    files = [f for f in files if f.filename]
    bad = [f.filename for f in files if Path(f.filename).suffix.lower() not in b["accept"]]
    if bad or not files:
        raise HTTPException(400, f"Only {', '.join(b['accept'])} files are accepted. Rejected: {', '.join(bad) or 'no file selected'}")
    if not b["multi"] and len(files) > 1:
        raise HTTPException(400, "This bot accepts only one input file.")
    clear_inputs(job, bot_id)
    for f in files:
        name = Path(f.filename).name
        if bot_id == "seo" and not name.lower().startswith("batch"):
            name = "batch-" + name
        with open(bp(job, bot_id, "input") / name, "wb") as out:
            shutil.copyfileobj(f.file, out)
    word = "file" if len(files) == 1 else "files"
    return {"message": f"{len(files)} {word} uploaded. Click Run when you are ready."}


@app.post("/api/jobs/{job}/bots/{bot_id}/use-previous")
def api_use_previous(job: str, bot_id: str):
    check_bot(job, bot_id)
    if busy_here(job, bot_id):
        raise HTTPException(409, "The bot is running.")
    return {"message": use_previous(job, bot_id)}


class RunBody(BaseModel):
    action: str = "run"
    source: str = ""


@app.post("/api/jobs/{job}/bots/{bot_id}/run")
def api_run(job: str, bot_id: str, body: RunBody):
    check_bot(job, bot_id)
    with LOCK:
        if busy_here(job, bot_id):
            raise HTTPException(409, "This bot is already running.")
        plan = load_plan(job)
        side = bot_id in SIDE_BOTS and current_auto_step(plan or {}) != bot_id
        if plan and plan.get("mode") == "auto" and plan.get("status") == "running" and not side:
            raise HTTPException(409, "Auto is running these steps. Pause auto to use Run yourself.")
        err = check_ready(job, bot_id)
        if err:
            raise HTTPException(400, err)
        start_bot(job, bot_id, body.action, body.source)
    source = SOURCE_NAMES.get(body.source, "")
    return {"message": f"{BOTS[bot_id]['name']}" + (f" ({source})" if source else "") + " started."}


class SourceBody(BaseModel):
    source: str


@app.get("/api/jobs/{job}/bots/{bot_id}/workers")
def bot_workers(job: str, bot_id: str):
    """Live Local SEO worker cards; fast (no LOCK), so the card updates even while /api/state is slow."""
    entry = PROCS.get(bot_id) or {}
    proc = entry.get("proc") if entry.get("job") == job else None
    return {"running": bool(proc and proc.poll() is None), "data": WORKERS_LIVE.get((job, bot_id))}


@app.post("/api/jobs/{job}/bots/{bot_id}/source")
def api_source(job: str, bot_id: str, body: SourceBody):
    """Remember the run mode (SEO: Claude Desktop or Local Claude Code) for Run, Resume and Auto."""
    check_bot(job, bot_id)
    b = BOTS[bot_id]
    if bot_id == "scrape" or body.source not in (b.get("sources") or {}):
        raise HTTPException(400, "Unknown run mode.")
    with LOCK:
        if busy_here(job, bot_id):
            raise HTTPException(409, "Stop the bot first, then change the run mode.")
        STATE[job][bot_id]["source"] = body.source
        save_status(job)
    return {"message": f"{b['name']} will use {SOURCE_NAMES.get(body.source, body.source)}."}


@app.post("/api/jobs/{job}/bots/{bot_id}/stop")
def api_stop(job: str, bot_id: str):
    check_bot(job, bot_id)
    with LOCK:
        if job not in STATE:
            load_job(job)
        if not any(info["job"] == job for info in PROCS.values()):
            raise HTTPException(400, "This bot is not running.")
        plan = load_plan(job) or blank_plan()
        running = halt_job(job, plan, "Stopped. Nothing will start again until you click Resume.")
    kill_running(running)
    return {"message": "All bots stopped. Nothing will start again until you click Resume."}


@app.post("/api/jobs/{job}/bots/{bot_id}/tool/{tool_id}")
def api_tool(job: str, bot_id: str, tool_id: str):
    if bot_id == "seo" and tool_id == "chrome":
        bat = BOTS_DIR / "3_seo_creation" / "start_chrome.bat"
        subprocess.Popen(["cmd", "/c", "start", "", str(bat)], cwd=str(bat.parent))
        return {"message": "Opening the Claude Chrome window. Sign in to claude.ai there the first time."}
    if bot_id == "collections" and tool_id == "shopify":
        if PROCS.get("collections"):
            raise HTTPException(409, "Create Collections is running and already uses the Shopify Chrome window.")
        script = BOTS["collections"]["script"]
        subprocess.Popen([sys.executable, str(script), "--login"], cwd=str(script.parent),
                         env=dict(os.environ, BOT_WORK_DIR=str(COLLECTIONS_WORK)),
                         creationflags=subprocess.CREATE_NO_WINDOW)
        return {"message": "Opening the Shopify Chrome window. Log in, choose the store, then close the window."}
    if bot_id == "collections" and tool_id == "delete_profile":
        if PROCS.get("collections"):
            raise HTTPException(409, "Create Collections is running. Stop it before deleting the Shopify profile.")
        return {"message": delete_shopify_profile()}
    raise HTTPException(404, "Unknown tool.")


SHOPIFY_PROFILE = ROOT / "browser_profiles" / "shopify"


def delete_shopify_profile():
    if not SHOPIFY_PROFILE.exists():
        return "There is no Shopify profile to delete."
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | "
                    "Where-Object { $_.CommandLine -like '*browser_profiles\\shopify*' } | "
                    "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"],
                   capture_output=True)
    for _ in range(10):
        shutil.rmtree(SHOPIFY_PROFILE, ignore_errors=True)
        if not SHOPIFY_PROFILE.exists():
            return "Shopify profile deleted. Click Open Shopify Chrome to log in again."
        time.sleep(1)
    raise HTTPException(500, "Some Shopify profile files are still in use. Close the Shopify Chrome window and try again.")


REVIEW_CONFIG = BOTS_DIR / "review_writing" / "config.json"
DEFAULT_REVIEW_INSTRUCTION = (
    "Generate realistic, varied, product-specific synthetic reviews for my university project. "
    "Never use generic placeholders. Ensure unique review texts, natural language, varied lengths "
    "and rating-appropriate sentiment. Divide ratings equally as requested and provide the CSV file "
    "directly. Identify the dataset as synthetic academic data."
)


def review_instruction():
    try:
        text = json.loads(REVIEW_CONFIG.read_text(encoding="utf-8")).get("instruction")
    except (OSError, ValueError):
        return DEFAULT_REVIEW_INSTRUCTION
    if text is None:
        return DEFAULT_REVIEW_INSTRUCTION
    return str(text)


class ReviewInstructionBody(BaseModel):
    instruction: str = ""


@app.post("/api/reviewwrite/instruction")
def api_review_instruction(body: ReviewInstructionBody):
    text = body.instruction.strip()
    existing = {}
    try:
        existing = json.loads(REVIEW_CONFIG.read_text(encoding="utf-8"))
        if not isinstance(existing, dict):
            existing = {}
    except (OSError, ValueError):
        existing = {}
    existing["instruction"] = text
    REVIEW_CONFIG.write_text(json.dumps(existing, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    if text:
        return {"message": "Custom instruction saved. The review bot pastes it with the fixed command on every send."}
    return {"message": "Custom instruction cleared. The review bot sends only the fixed command."}


SEO_CONFIG = BOTS_DIR / "3_seo_creation" / "config.json"
DEFAULT_VENDOR = "Pretty and Practical"


def seo_vendor():
    try:
        return json.loads(SEO_CONFIG.read_text(encoding="utf-8")).get("vendor") or DEFAULT_VENDOR
    except (OSError, ValueError):
        return DEFAULT_VENDOR


class VendorBody(BaseModel):
    vendor: str = ""


@app.post("/api/seo/vendor")
def api_seo_vendor(body: VendorBody):
    vendor = body.vendor.strip()
    if not vendor:
        raise HTTPException(400, "Vendor cannot be empty.")
    with LOCK:
        cfg = json.loads(SEO_CONFIG.read_text(encoding="utf-8"))
        cfg["vendor"] = vendor
        SEO_CONFIG.write_text(json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return {"message": f"Vendor saved: {vendor}. The SEO bot fills it when Claude leaves Vendor empty "
                       "(used from the next SEO run)."}


COLLECTIONS_CONFIG = BOTS_DIR / "collections_create" / "config.json"
COLLECTIONS_LINK = re.compile(r"^https://admin\.shopify\.com/store/[A-Za-z0-9-]+/collections$")


def collections_link():
    try:
        return json.loads(COLLECTIONS_CONFIG.read_text(encoding="utf-8")).get("collections_url", "")
    except (OSError, ValueError):
        return ""


class LinkBody(BaseModel):
    link: str = ""


@app.post("/api/collections/link")
def api_collections_link(body: LinkBody):
    link = body.link.strip().split("?")[0].split("#")[0].rstrip("/")
    if not COLLECTIONS_LINK.match(link):
        raise HTTPException(400, "Paste the store's collections page link, like "
                                 "https://admin.shopify.com/store/7bc63c/collections")
    if PROCS.get("collections"):
        raise HTTPException(409, "Create Collections is running. Stop it before changing the link.")
    with LOCK:
        cfg = json.loads(COLLECTIONS_CONFIG.read_text(encoding="utf-8"))
        cfg["collections_url"] = link
        COLLECTIONS_CONFIG.write_text(json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return {"message": f"Shopify link saved: {link}. The bot only opens pages under this link."}


@app.post("/api/jobs/{job}/bots/{bot_id}/clear-log")
def api_clear_log(job: str, bot_id: str):
    check_bot(job, bot_id)
    with LOCK:
        LOG_TAIL[(job, bot_id)].clear()
        (job_dir(job) / "logs" / f"{bot_id}.log").write_text("", encoding="utf-8")
    return {"message": "Log cleared."}


class PathBody(BaseModel):
    path: str
    mode: str = "file"  # file | folder | select


@app.post("/api/open")
def api_open(body: PathBody):
    p = inside(body.path)
    if not p.exists():
        raise HTTPException(404, "File or folder not found.")
    if body.mode == "select" and p.is_file():
        subprocess.Popen(["explorer", "/select,", str(p)])
    elif body.mode == "folder":
        os.startfile(str(p if p.is_dir() else p.parent))
    else:
        os.startfile(str(p))
    return {"message": "Opened."}


@app.get("/api/download")
def api_download(path: str):
    p = inside(path)
    if not p.is_file():
        raise HTTPException(404, "File not found.")
    return FileResponse(p, filename=p.name)


@app.get("/api/zip")
def api_zip(path: str):
    p = inside(path, JOBS)
    if not p.is_dir():
        raise HTTPException(404, "Folder not found.")
    TMP.mkdir(parents=True, exist_ok=True)
    for old in TMP.glob("*.zip"):
        if time.time() - old.stat().st_mtime > 3600:
            old.unlink(missing_ok=True)
    base = TMP / f"{p.parent.parent.name}_{p.name}_{time.strftime('%Y%m%d_%H%M%S')}"
    archive = shutil.make_archive(str(base), "zip", root_dir=p)
    return FileResponse(archive, filename=Path(archive).name)


@app.get("/api/jobs/{job}/gallery/{key}")
def api_gallery(job: str, key: str):
    if key not in IMG:
        raise HTTPException(404, "Unknown image folder.")
    root = section_image_root(job, key)
    out = []
    for d in sorted(root.iterdir(), key=lambda d: d.name):
        if not d.is_dir():
            continue
        imgs = sorted((f for f in d.iterdir() if f.suffix.lower() in IMAGE_EXTS), key=lambda f: f.name)
        if imgs:
            out.append({"sku": d.name, "path": str(d), "count": len(imgs),
                        "images": [{"name": f.name, "path": str(f)} for f in imgs]})
    return {"key": key, "label": IMG_LABEL[key], "path": str(root), "folders": out}


# ------------------------------------------------------- reviews allocation
_pending_cache = {"sig": None, "data": None}
_review_run_lock = threading.Lock()
_review_run = {
    "status": "idle", "done": 0, "total": 0, "item": "", "message": "",
    "started": 0, "ended": 0, "path": "",
}


def review_run_view(job=""):
    with _review_run_lock:
        run = dict(_review_run)
    if job and run.get("job") and run["job"] != job:
        return {"status": "idle", "done": 0, "total": 0, "item": "", "message": "",
                "started": 0, "ended": 0, "path": "", "job": job}
    return run


def review_run_update(**values):
    with _review_run_lock:
        _review_run.update(values)


_MISSING_TYPES_CACHE = {}  # job -> (key, time, result)


def missing_review_types(job):
    """Cached: the page asks this for every job and bot each refresh, and reading the SEO file and every
    reviews folder took seconds. Read again when the SEO file changes, or after 30 seconds."""
    seo_file = bp(job, "seo", "output") / "products_output.csv"
    try:
        st = seo_file.stat()
        key = (st.st_mtime, st.st_size)
    except OSError:
        key = None
    hit = _MISSING_TYPES_CACHE.get(job)
    if hit and hit[0] == key and time.time() - hit[1] < 30:
        return list(hit[2])
    result = _missing_review_types_uncached(job)
    _MISSING_TYPES_CACHE[job] = (key, time.time(), list(result))
    return result


def _missing_review_types_uncached(job):
    """Product types in this job's SEO file that still have no collections reviews folder."""
    seo_file = bp(job, "seo", "output") / "products_output.csv"
    if not seo_file.is_file():
        return []
    folders = review_folder_types()
    seen = []
    keys = set()
    for product in load_review_products(seo_file):
        product_type = re.sub(r"\s+", " ", product["type"]).strip()
        key = product_type.lower()
        if not product_type or key in keys:
            continue
        keys.add(key)
        if key in folders:
            own = REVIEWS_ROOT / product_type
            count = 0
            if own.is_dir():
                for path in own.glob("*600_fictional_reviews.csv"):
                    try:
                        with path.open(newline="", encoding="utf-8-sig") as handle:
                            count += max(sum(1 for _ in csv.reader(handle)) - 1, 0)
                    except OSError:
                        continue
            if 0 < count < 500:
                seen.append(product_type)
            continue
        seen.append(product_type)
    return seen


def folder_has_reviews(folder):
    """A header-only CSV is not a saved review file."""
    if not folder.is_dir():
        return False
    for path in folder.glob("*.csv"):
        try:
            with path.open(newline="", encoding="utf-8-sig") as handle:
                reader = csv.reader(handle)
                next(reader, None)
                for row in reader:
                    if any(str(cell or "").strip() for cell in row):
                        return True
        except OSError:
            continue
    return False


def review_folder_types():
    """Folder 'Dog Bed, Human Size Dog Bed' covers both type names. Empty folders do not count."""
    found = {}
    if not REVIEWS_ROOT.is_dir():
        return found
    for entry in REVIEWS_ROOT.iterdir():
        if not entry.is_dir() or not folder_has_reviews(entry):
            continue
        for part in entry.name.split(","):
            key = part.strip().lower()
            if key and key not in found:
                found[key] = entry.name
    return found


def current_review_input(job):
    try:
        chosen = json.loads(review_paths(job)["selected"].read_text(encoding="utf-8")).get("path", "")
        path = Path(chosen)
    except (OSError, json.JSONDecodeError, AttributeError):
        return None
    if not path.is_file():
        return None
    try:
        inside(path)
    except HTTPException:
        return None
    return path


def _row_value(row, *names):
    lookup = {}
    for key, value in row.items():
        if key is None:
            continue
        lookup[str(key).strip().lower()] = "" if value is None else str(value).strip()
    for name in names:
        value = lookup.get(name.lower(), "")
        if value:
            return value
    return ""


def _iter_sheet_rows(path):
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            yield from csv.DictReader(f)
        return
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = ["" if cell is None else str(cell).strip() for cell in next(rows, [])]
        for values in rows:
            if values is None:
                continue
            yield {header[i]: values[i] for i in range(min(len(header), len(values))) if header[i]}
    finally:
        wb.close()


def load_review_products(path):
    products = []
    seen = set()
    if path is None or not path.is_file():
        return products
    for row in _iter_sheet_rows(path):
        handle = _row_value(row, "URL handle", "Handle", "product_handle")
        if not handle or handle in seen:
            continue
        seen.add(handle)
        products.append({
            "handle": handle,
            "sku": _row_value(row, "SKU"),
            "type": _row_value(row, "Type"),
            "title": _row_value(row, "Title"),
        })
    return products


def reviews_pending_cached(job):
    chosen = current_review_input(job)
    pending_sheet = review_paths(job)["pending"]
    try:
        folders = review_folder_types()
        sig = (
            job,
            str(chosen) if chosen else "",
            chosen.stat().st_mtime_ns if chosen else 0,
            tuple(sorted(folders.items())),
        )
    except OSError as exc:
        return {"count": 0, "types": [], "products": 0, "path": str(pending_sheet),
                "input": "", "input_name": "", "selected": False, "error": str(exc)}
    if _pending_cache["sig"] == sig and _pending_cache["data"] is not None:
        return _pending_cache["data"]

    if chosen is None:
        data = {
            "count": 0, "types": [], "products": 0, "path": str(pending_sheet),
            "input": "", "input_name": "", "selected": False, "folders": str(REVIEWS_ROOT),
        }
        _pending_cache["sig"] = sig
        _pending_cache["data"] = data
        return data

    products = load_review_products(chosen)
    grouped = {}
    for product in products:
        grouped.setdefault(product["type"], []).append(product)
    missing = []
    for typ in sorted(grouped, key=lambda name: name.lower()):
        if typ.strip().lower() in folders:
            continue
        items = grouped[typ]
        missing.append({
            "type": typ or "(blank type)",
            "products": len(items),
            "skus": ", ".join(item["sku"] for item in items if item["sku"]),
            "handles": ", ".join(item["handle"] for item in items),
        })
    data = {
        "count": len(missing),
        "types": missing,
        "products": len(products),
        "path": str(pending_sheet),
        "input": str(chosen),
        "input_name": chosen.name,
        "selected": True,
        "folders": str(REVIEWS_ROOT),
    }
    try:
        write_pending_sheet(job, missing)
    except OSError:
        return data
    _pending_cache["sig"] = sig
    _pending_cache["data"] = data
    return data


def write_pending_sheet(job, missing):
    pending_sheet = review_paths(job)["pending"]
    pending_sheet.parent.mkdir(parents=True, exist_ok=True)
    tmp = pending_sheet.with_suffix(".tmp.csv")
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=["Type", "Products", "SKUs", "Handles", "Note"])
        writer.writeheader()
        if missing:
            for item in missing:
                writer.writerow({
                    "Type": item["type"], "Products": item["products"],
                    "SKUs": item["skus"], "Handles": item["handles"],
                    "Note": "Review folder still needed",
                })
        else:
            writer.writerow({
                "Type": "", "Products": 0, "SKUs": "", "Handles": "",
                "Note": "No collection types are pending. Every product type already has a reviews folder.",
            })
    os.replace(tmp, pending_sheet)


class RatingShare(BaseModel):
    rating: int
    percent: int


class ReviewPlanItem(BaseModel):
    handle: str
    sku: str = ""
    type: str = ""
    title: str = ""
    rating: float
    reviews: int
    match_mix: bool = True


class ReviewPlanBody(BaseModel):
    count_start: int = 20
    count_end: int = 50
    rating_start: float = 4.1
    rating_end: float = 5.0
    shares: list[RatingShare] = []
    exact_average: bool = False
    products: list[ReviewPlanItem]


class ReviewPreviewBody(BaseModel):
    count_start: int = 20
    count_end: int = 50
    rating_start: float = 4.1
    rating_end: float = 5.0


COUNT_OPTIONS = (
    (10, 20), (10, 30), (10, 40), (10, 50),
    (20, 40), (20, 50), (30, 50),
    (20, 60), (40, 80), (50, 89),
)


@app.get("/api/reviews/products")
def api_review_products(job: str = ""):
    job = job or get_active()
    chosen = current_review_input(job)
    if chosen is None:
        raise HTTPException(400, "Choose a product file first.")
    folders = review_folder_types()
    products = []
    pools = {}
    for product in load_review_products(chosen):
        folder = folders.get(product["type"].strip().lower(), "")
        lengths = {"short": 0, "medium": 0, "large": 0}
        stock = {rating: 0 for rating in range(1, 6)}
        files = review_files_for_type(product["type"], folders) if folder else None
        if files:
            if product["type"] not in pools:
                pools[product["type"]] = load_review_pool(files)
            pool = pools[product["type"]]
            lengths = length_summary(pool)
            stock.update(pool_stock(pool))
        products.append({**product, "folder": folder, "pending": not folder, "lengths": lengths, "stock": stock})
    pending = reviews_pending_cached(job)
    return {"products": products, "pending": pending["count"], "input": str(chosen or ""), "input_name": chosen.name if chosen else ""}


def remember_review_input(job, dest):
    paths = review_paths(job)
    paths["input"].mkdir(parents=True, exist_ok=True)
    paths["selected"].write_text(json.dumps({"path": str(dest)}), encoding="utf-8")


@app.post("/api/reviews/input")
async def api_review_input(job: str = "", file: UploadFile = File(...)):
    job = job or get_active()
    name = Path(file.filename or "").name
    if Path(name).suffix.lower() not in {".csv", ".xlsx"}:
        raise HTTPException(400, "Choose a CSV or Excel file (.csv or .xlsx).")
    folder = review_paths(job)["input"]
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.iterdir():
        if old.is_file():
            old.unlink()
    dest = folder / name
    with open(dest, "wb") as out:
        shutil.copyfileobj(file.file, out)
    try:
        products = load_review_products(dest)
    except Exception as exc:
        dest.unlink(missing_ok=True)
        raise HTTPException(400, f"Could not read that file. {exc}") from exc
    if not products:
        dest.unlink(missing_ok=True)
        raise HTTPException(400, "No products found. The file needs a URL handle column, plus SKU and Type.")
    remember_review_input(job, dest)
    _pending_cache["sig"] = None
    _pending_cache["data"] = None
    return {"message": f"{name} selected. {len(products)} products found.", "path": str(dest), "products": len(products)}


@app.post("/api/reviews/use-previous")
def api_reviews_use_previous(job: str = ""):
    job = job or get_active()
    src = bp(job, "seo", "output") / "products_output.csv"
    if not src.is_file():
        raise HTTPException(400, "Step 3 has not produced products_output.csv yet.")
    folder = review_paths(job)["input"]
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.iterdir():
        if old.is_file():
            old.unlink()
    dest = folder / src.name
    shutil.copy2(src, dest)
    try:
        products = load_review_products(dest)
    except Exception as exc:
        dest.unlink(missing_ok=True)
        raise HTTPException(400, f"Could not read the Step 3 file. {exc}") from exc
    if not products:
        dest.unlink(missing_ok=True)
        raise HTTPException(400, "The Step 3 file has no products with a URL handle.")
    remember_review_input(job, dest)
    _pending_cache["sig"] = None
    _pending_cache["data"] = None
    return {"message": f"products_output.csv from Step 3 is now the input. {len(products)} products.",
            "path": str(dest), "products": len(products)}


def rating_steps(start, end):
    return [value / 10 for value in range(round(float(start) * 10), round(float(end) * 10) + 1)]


def exact_split(count, target):
    tenths = round(float(target) * 10)
    if (tenths - 40) * count % 10 != 0:
        return None
    fives = (tenths - 40) * count // 10
    if fives < 0 or fives > count:
        return None
    return fives, count - fives


def stock_allows(count, target, stock):
    split = exact_split(count, target)
    if split is None:
        return False
    fives, fours = split
    return fives <= stock.get(5, 0) and fours <= stock.get(4, 0)


def quota_for_exact(count, target):
    split = exact_split(count, target)
    if split is None:
        raise ValueError(f"{target} cannot be an exact average with {count} reviews when the files only contain ratings 4 and 5")
    fives, fours = split
    quota = {}
    if fives:
        quota[5] = fives
    if fours:
        quota[4] = fours
    return quota


def pick_count(counts, targets, stock):
    random.shuffle(counts)
    for count in counts:
        possible = [target for target in targets if stock_allows(count, target, stock)]
        if possible:
            return count, random.choice(possible)
    return None


def assign_one(stock, rating_start, rating_end, count_start, count_end, irregular=False):
    """About 30 percent of products get a middle count such as 23 or 38.
    The rest stay on counts 10 apart, such as 20, 30 and 40.
    A short folder is lowered to a smaller count."""
    targets = rating_steps(rating_start, rating_end)

    def split(counts):
        return [count for count in counts if (count % 10 != 0) == irregular], [count for count in counts if (count % 10 != 0) != irregular]

    preferred, other = split(range(count_start, count_end + 1))
    found = pick_count(preferred, targets, stock) or pick_count(other, targets, stock)
    if found:
        return found[0], found[1], False
    preferred, other = split(range(count_start - 1, 0, -1))
    found = pick_count(preferred, targets, stock) or pick_count(other, targets, stock)
    if found:
        return found[0], found[1], True
    return None


def check_average_range(body):
    if (body.count_start, body.count_end) not in COUNT_OPTIONS:
        raise HTTPException(400, "Choose one of the review count options.")
    start = round(body.rating_start * 10)
    end = round(body.rating_end * 10)
    if start < 40 or end > 50 or start > end:
        raise HTTPException(400, "Average must be from 4.0 to 5.0, and the start cannot be above the end.")
    return start, end


def validate_review_plan(body: ReviewPlanBody):
    if body.exact_average:
        start, end = check_average_range(body)
        if not body.products:
            raise HTTPException(400, "No products to save.")
        for item in body.products:
            if not item.handle.strip():
                raise HTTPException(400, "Every row needs a handle.")
            if item.reviews < 1 or item.reviews > 89:
                raise HTTPException(400, f"{item.handle}: review count must be from 1 to 89.")
            tenths = round(item.rating * 10)
            if tenths < start or tenths > end:
                raise HTTPException(400, f"{item.handle}: average must stay inside {body.rating_start} to {body.rating_end}.")
        return
    if body.count_start < 1 or body.count_end > 200 or body.count_start > body.count_end:
        raise HTTPException(400, "Review counts must be from 1 to 200, and the start cannot be above the end.")
    if not body.shares:
        raise HTTPException(400, "please enter proper values in %")
    seen = set()
    for share in body.shares:
        if share.rating < 1 or share.rating > 5 or share.rating in seen or share.percent < 0 or share.percent > 100:
            raise HTTPException(400, "please enter proper values in %")
        if share.rating == 5 and share.percent > 20:
            raise HTTPException(400, "A product cannot use more than 20% reviews rated 5.")
        seen.add(share.rating)
    if sum(share.percent for share in body.shares) != 100:
        raise HTTPException(400, "please enter proper values in %")
    if not body.products:
        raise HTTPException(400, "No products to save.")
    for item in body.products:
        if not item.handle.strip():
            raise HTTPException(400, "Every row needs a handle.")
        if item.reviews < 1 or item.reviews > 200:
            raise HTTPException(400, f"{item.handle}: review count must be from 1 to 200.")
        if item.rating < 1 or item.rating > 5:
            raise HTTPException(400, f"{item.handle}: target rating must be from 1 to 5.")


@app.post("/api/reviews/preview")
def api_review_preview(body: ReviewPreviewBody, job: str = ""):
    job = job or get_active()
    check_average_range(body)
    chosen = current_review_input(job)
    if chosen is None:
        raise HTTPException(400, "Choose a product file first.")
    folders = review_folder_types()
    pools = {}
    rows = []
    for product in load_review_products(chosen):
        folder = folders.get(product["type"].strip().lower(), "")
        files = review_files_for_type(product["type"], folders) if folder else None
        base = {**product, "folder": folder, "pending": not files}
        if not files:
            rows.append({**base, "reviews": 0, "rating": 0, "reduced": False})
            continue
        if product["type"] not in pools:
            pools[product["type"]] = pool_stock(load_review_pool(files))
        assigned = assign_one(
            pools[product["type"]], body.rating_start, body.rating_end,
            body.count_start, body.count_end, irregular=random.random() < 0.30,
        )
        if assigned is None:
            rows.append({**base, "reviews": 0, "rating": 0, "reduced": False})
            continue
        count, rating, reduced = assigned
        rows.append({**base, "reviews": count, "rating": rating, "reduced": reduced})
    if not any(row["reviews"] for row in rows):
        raise HTTPException(400, "No product could be given reviews from its folder.")
    return {"products": rows}


@app.post("/api/reviews/plan")
def api_review_plan(body: ReviewPlanBody, job: str = ""):
    validate_review_plan(body)
    with _review_run_lock:
        if _review_run["status"] == "running":
            raise HTTPException(409, "Reviews are already being allocated.")
    job = job or get_active()
    review_run_update(status="running", done=0, total=len(body.products), item="", message="",
                      started=time.time(), ended=0, path="", job=job)
    threading.Thread(target=run_review_allocation, args=(body, job), daemon=True).start()
    return {"message": "Allocating reviews.", "total": len(body.products)}


def allocation_message(rows, averages, skipped, reduced):
    message = f"Saved {len(rows)} reviews for {len(averages)} products."
    if reduced:
        message += f" {reduced} product{'s' if reduced != 1 else ''} got fewer reviews because the folder did not have enough reviews of those ratings."
    if skipped:
        parts = [f"{name}: {count} product{'s' if count != 1 else ''} ({reason})" for (name, reason), count in skipped.items()]
        extra = ""
        if len(parts) > 6:
            extra = f" And {len(parts) - 6} more types."
            parts = parts[:6]
        message += " Skipped " + "; ".join(parts) + "." + extra
    return message


def random_review_body(job):
    """Each batch of 10 products gets its own random count range."""
    chosen = current_review_input(job)
    if chosen is None:
        raise HTTPException(400, "Choose a product file first.")
    folders = review_folder_types()
    pools = {}
    items = []
    used = []
    products = load_review_products(chosen)
    for start in range(0, len(products), 10):
        batch = products[start:start + 10]
        count_start, count_end = random.choice(COUNT_OPTIONS)
        used.append(f"{count_start}–{count_end}")
        for product in batch:
            folder = folders.get(product["type"].strip().lower(), "")
            files = review_files_for_type(product["type"], folders) if folder else None
            if not files:
                continue
            if product["type"] not in pools:
                pools[product["type"]] = pool_stock(load_review_pool(files))
            assigned = assign_one(
                pools[product["type"]], 4.1, 5.0, count_start, count_end,
                irregular=random.random() < 0.30,
            )
            if assigned is None:
                continue
            count, rating, _reduced = assigned
            items.append(ReviewPlanItem(
                handle=product["handle"], sku=product["sku"], type=product["type"],
                title=product["title"], reviews=count, rating=rating, match_mix=False,
            ))
    if not items:
        raise HTTPException(400, "No product could be given reviews from its folder.")
    return ReviewPlanBody(
        count_start=10, count_end=20, rating_start=4.1, rating_end=5.0,
        exact_average=True, products=items,
    ), used


def begin_random_reviews(job, plan):
    prepare_reviews_input(job)
    body, used = random_review_body(job)
    with _review_run_lock:
        if _review_run["status"] == "running":
            raise HTTPException(409, "Reviews are already being allocated.")
    review_run_update(status="running", done=0, total=len(body.products), item="", message="",
                      started=time.time(), ended=0, path="", job=job)
    shown = ", ".join(dict.fromkeys(used))
    plan["status"] = "running"
    plan["hold"] = ""
    plan["message"] = (
        f"Auto is allocating reviews{step_where(plan)}. "
        f"Each batch of 10 got a random count: {shown}."
    )
    save_plan(job, plan)
    threading.Thread(target=run_review_allocation, args=(body, job, True), daemon=True).start()


def run_review_allocation(body, job, chain=False):
    status = "failed"
    try:
        def progress(done, item):
            review_run_update(done=done, item=item)

        rows, averages, skipped, planned, reduced = build_review_rows(body, progress)
        paths = review_paths(job)
        paths["output"].mkdir(parents=True, exist_ok=True)
        with open(paths["plan"], "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=[
                "handle", "sku", "type", "title", "reviews", "target_rating",
            ])
            writer.writeheader()
            writer.writerows(planned)
        copied = write_reviews_output(job, rows)
        message = allocation_message(rows, averages, skipped, reduced)
        if copied:
            message += f" Each section folder under auto/output has its own reviews output.csv ({copied} sections)."
        review_run_update(status="done", done=len(body.products), item="", ended=time.time(),
                          path=str(paths["sheet"]), message=message)
        status = "done"
    except Exception as exc:
        detail = exc.detail if isinstance(exc, HTTPException) else str(exc)
        review_run_update(status="failed", item="", ended=time.time(), message=str(detail))
    if chain:
        try:
            advance_auto(job, "reviews", status)
        except Exception as error:
            add_log(job, "seo", f"Auto could not continue after reviews: {error}")


@app.get("/api/reviews/progress")
def api_reviews_progress(job: str = ""):
    return review_run_view(job or get_active())


def reviews_output_info(job):
    sheet = review_paths(job)["sheet"]
    info = {"path": str(sheet), "name": sheet.name, "rows": 0, "exists": False}
    if not sheet.is_file():
        return info
    try:
        with open(sheet, newline="", encoding="utf-8-sig") as f:
            info["rows"] = max(sum(1 for row in csv.reader(f) if row) - 1, 0)
        info["exists"] = True
    except OSError:
        pass
    return info


def format_review_date(value):
    value = (value or "").strip()
    for fmt, raw in (("%Y-%m-%d", value[:10]), ("%m/%d/%Y", value), ("%d/%m/%Y", value)):
        try:
            found = datetime.strptime(raw, fmt)
            return f"{found.month}/{found.day}/{found.year}"
        except ValueError:
            continue
    return value


def group_by_length(items):
    """Shorter third, middle third and longer third of this collection."""
    ordered = sorted(items, key=lambda item: (len(item["body"]), item["title"]))
    count = len(ordered)
    short_end = count // 3
    large_start = count - (count // 3)
    pool = {"short": [], "medium": [], "large": []}
    for index, item in enumerate(ordered):
        if index < short_end:
            key = "short"
        elif index >= large_start:
            key = "large"
        else:
            key = "medium"
        item["bucket"] = key
        pool[key].append(item)
    return pool


def review_files_for_type(product_type, folders=None):
    if folders is None:
        folders = review_folder_types()
    folder_name = folders.get((product_type or "").strip().lower())
    if not folder_name:
        return None
    folder = REVIEWS_ROOT / folder_name
    files = sorted(path for path in folder.glob("*.csv") if path.is_file())
    return files or None


def load_review_pool(files):
    items = []
    for path in files:
        with open(path, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                raw = (row.get("rating") or "").strip()
                try:
                    tenths = round(float(raw) * 10)
                except ValueError:
                    continue
                if tenths not in {10, 20, 30, 40, 50}:
                    continue
                items.append({
                    "title": row.get("title") or "",
                    "body": row.get("body") or "",
                    "rating": raw,
                    "tenths": tenths,
                    "review_date": row.get("review_date") or "",
                    "reviewer_name": row.get("reviewer_name") or "",
                })
    return group_by_length(items)


def length_summary(pool):
    summary = {}
    for key in ("short", "medium", "large"):
        sizes = [len(item["body"]) for item in pool[key]]
        summary[key] = len(sizes)
        if sizes:
            summary[f"{key}_from"] = min(sizes)
            summary[f"{key}_to"] = max(sizes)
            summary[f"{key}_avg"] = round(sum(sizes) / len(sizes))
        else:
            summary[f"{key}_from"] = 0
            summary[f"{key}_to"] = 0
            summary[f"{key}_avg"] = 0
    return summary


def rating_quota(count, shares):
    raw = [count * share.percent / 100 for share in shares]
    counts = [int(value) for value in raw]
    leftover = count - sum(counts)
    order = sorted(range(len(shares)), key=lambda index: (raw[index] - counts[index], -index), reverse=True)
    for step in range(leftover):
        counts[order[step]] += 1
    ratings = [share.rating for share in shares]
    if 5 in ratings:
        index = ratings.index(5)
        cap = count * 20 // 100
        if counts[index] > cap:
            extra = counts[index] - cap
            counts[index] = cap
            if 4 not in ratings:
                raise ValueError("Rating 5 would go over 20%. Put the remaining percent on rating 4.")
            counts[ratings.index(4)] += extra
    return {ratings[index]: counts[index] for index in range(len(ratings)) if counts[index] > 0}


def quota_for_target(count, target):
    """Exact average from ratings 4 and 5, with rating 5 capped at 20%."""
    tenths = round(float(target) * 10)
    cap = count * 20 // 100
    if (tenths - 40) * count % 10 != 0:
        raise ValueError(
            f"{target} cannot be an exact average with {count} reviews when the files only contain ratings 4 and 5"
        )
    fives = (tenths - 40) * count // 10
    if fives < 0 or fives > count:
        raise ValueError(
            f"{target} cannot be made from ratings 4 and 5"
        )
    if fives > cap:
        raise ValueError(
            f"{target} needs {fives} reviews rated 5 out of {count}, which is over the 20% limit"
        )
    quota = {}
    if fives:
        quota[5] = fives
    fours = count - fives
    if fours:
        quota[4] = fours
    return quota


def pool_stock(pool):
    stock = {}
    for key in ("short", "medium", "large"):
        for item in pool[key]:
            rating = item["tenths"] // 10
            stock[rating] = stock.get(rating, 0) + 1
    return stock


def quota_that_fits(pool, count, shares, match_mix, target):
    """Largest count at or below the request that this folder can actually fill."""
    stock = pool_stock(pool)
    for size in range(count, 0, -1):
        try:
            quota = rating_quota(size, shares) if match_mix else quota_for_target(size, target)
        except ValueError:
            continue
        if all(stock.get(rating, 0) >= need for rating, need in quota.items()):
            return size, quota
    return 0, None


def pick_quota(pool, quota):
    grouped = {}
    for key in ("short", "medium", "large"):
        for item in pool[key]:
            grouped.setdefault(item["tenths"], []).append(item)
    chosen = []
    for rating, need in quota.items():
        bucket = grouped.get(rating * 10, [])
        if len(bucket) < need:
            raise ValueError(f"only {len(bucket)} reviews rated {rating} are available, and {need} are needed")
        chosen.extend(random.sample(bucket, need))
    random.shuffle(chosen)
    return chosen


def build_review_rows(body, on_progress=None):
    rows = []
    averages = []
    planned = []
    skipped = {}
    reduced = 0
    pools = {}
    folders = review_folder_types()
    total = len(body.products)
    for index, item in enumerate(body.products):
        if on_progress:
            on_progress(index, item.handle)
        folder_name = folders.get((item.type or "").strip().lower())
        files = review_files_for_type(item.type, folders) if folder_name else None
        if not files:
            reason = "folder has no review file" if folder_name else "no matching folder"
            key = (item.type or "(blank type)", reason)
            skipped[key] = skipped.get(key, 0) + 1
            if on_progress:
                on_progress(index + 1, item.handle)
            continue
        try:
            if item.type not in pools:
                pools[item.type] = load_review_pool(files)
            if body.exact_average:
                stock = pool_stock(pools[item.type])
                if stock_allows(item.reviews, item.rating, stock):
                    size, quota = item.reviews, quota_for_exact(item.reviews, item.rating)
                else:
                    assigned = assign_one(
                        stock, body.rating_start, body.rating_end, body.count_start, body.count_end,
                        irregular=item.reviews % 10 != 0,
                    )
                    if assigned is None:
                        key = (item.type or "(blank type)", "not enough reviews for this average")
                        skipped[key] = skipped.get(key, 0) + 1
                        if on_progress:
                            on_progress(index + 1, item.handle)
                        continue
                    size, _target, was_reduced = assigned
                    if was_reduced:
                        reduced += 1
                    quota = quota_for_exact(size, _target)
            else:
                size, quota = quota_that_fits(pools[item.type], item.reviews, body.shares, item.match_mix, item.rating)
                if not quota:
                    key = (item.type or "(blank type)", "not enough reviews for this rating mix")
                    skipped[key] = skipped.get(key, 0) + 1
                    if on_progress:
                        on_progress(index + 1, item.handle)
                    continue
                if size < item.reviews:
                    reduced += 1
            picked = pick_quota(pools[item.type], quota)
        except ValueError as exc:
            raise HTTPException(400, f"{item.handle}: {exc}") from exc
        fives = sum(1 for review in picked if review["tenths"] == 50)
        if not body.exact_average and fives * 100 > len(picked) * 20:
            raise HTTPException(400, f"{item.handle}: rating 5 is over 20% of the reviews.")
        average = sum(review["tenths"] for review in picked) / 10 / len(picked)
        averages.append(f"{item.handle} {average:.2f}")
        planned.append({
            "handle": item.handle.strip(),
            "sku": item.sku.strip(),
            "type": item.type.strip(),
            "title": item.title.strip(),
            "reviews": len(picked),
            "target_rating": f"{average:.2f}",
        })
        for review in picked:
            rows.append({
                "title": review["title"],
                "body": review["body"],
                "rating": review["rating"],
                "review_date": format_review_date(review["review_date"]),
                "reviewer_name": review["reviewer_name"],
                "product_id": "",
                "product_handle": item.handle.strip(),
                "sku": item.sku.strip(),
            })
        if on_progress:
            on_progress(index + 1, item.handle)
    if not rows:
        detail = "; ".join(f"{name} ({reason})" for name, reason in skipped)
        raise HTTPException(400, f"No reviews were created. {detail}")
    if on_progress:
        on_progress(total, "")
    return rows, averages, skipped, planned, reduced


# ------------------------------------------------------------------ SKU creation
ASIN_IN_URL = re.compile(
    r"(?:/(?:dp|gp/product|gp/aw/d|product)/|(?:[?&]asin=))([A-Z0-9]{10})(?=[/?#&]|$)",
    re.I,
)
BARE_ASIN = re.compile(r"^[A-Z0-9]{10}$", re.I)
ASIN_IN_PATH = re.compile(r"/(B[A-Z0-9]{9})(?=[/?#]|$)", re.I)
EBAY_ITEM = re.compile(r"/itm/(?:[^/?#]+/)?(\d{10,14})(?=[/?#&]|$)", re.I)
BARE_EBAY = re.compile(r"^\d{10,14}$")
SKU_PREFIX = re.compile(r"^[A-Za-z0-9-]{1,24}$")


def sku_dir(job):
    folder = job_dir(job) / "sku creation"
    (folder / "output").mkdir(parents=True, exist_ok=True)
    return folder


def extract_asin(text):
    text = (text or "").strip()
    found = ASIN_IN_URL.search(text)
    if found:
        return found.group(1).upper()
    if BARE_ASIN.fullmatch(text):
        return text.upper()
    found = ASIN_IN_PATH.search(text)
    return found.group(1).upper() if found else ""


def extract_ebay_id(text):
    found = EBAY_ITEM.search(text or "")
    if found:
        return found.group(1)
    text = (text or "").strip()
    return text if BARE_EBAY.fullmatch(text) else ""


def identify_product(text):
    """Amazon ASIN or eBay item id. The site in the link decides which one it is."""
    raw = (text or "").strip()
    low = raw.lower()
    ebay = "ebay." in low or "/itm/" in low
    amazon = "amazon." in low or "amzn." in low or "/dp/" in low or "/gp/" in low
    if ebay and not amazon:
        code = extract_ebay_id(raw)
        return (code, "eBay") if code else ("", "")
    if BARE_EBAY.fullmatch(raw):
        return raw, "eBay"
    asin = extract_asin(raw)
    if asin and not ebay:
        return asin, "Amazon"
    if asin and amazon:
        return asin, "Amazon"
    code = extract_ebay_id(raw)
    if code:
        return code, "eBay"
    if asin:
        return asin, "Amazon"
    return "", ""


def build_sku(code, prefix):
    """Cut the id in half and write the second half before the first half.

    A 10-character Amazon ASIN becomes last 5 + first 5. A 12-digit eBay item
    id becomes last 6 + first 6. Every character of the id is kept.
    """
    half = len(code) // 2
    return f"{prefix}-{code[half:]}{code[:half]}-New"


def clean_prefix(prefix):
    prefix = (prefix or "").strip() or "PNP"
    if not SKU_PREFIX.fullmatch(prefix):
        raise HTTPException(400, "Prefix can use letters, numbers and a hyphen, up to 24 characters.")
    return prefix


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    return str(value).strip()


def links_from_sheet(path):
    """Product links from an uploaded Excel or CSV file."""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as handle:
            table = list(csv.reader(handle))
    elif suffix == ".xlsx":
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            table = [list(row) for row in wb.active.iter_rows(values_only=True)]
        finally:
            wb.close()
    else:
        raise HTTPException(400, "Upload an Excel file (.xlsx) or a CSV.")
    if not table:
        return []
    header = [cell_text(cell).lower() for cell in table[0]]
    link_col = next((i for i, name in enumerate(header) if name in {"link", "url", "links", "product link", "product url"}), None)
    found = []
    for row in table[1:] if link_col is not None else table:
        cells = [row[link_col]] if link_col is not None and link_col < len(row) else row
        for cell in cells:
            text = cell_text(cell)
            code, _source = identify_product(text)
            if code:
                found.append(text)
                break
    return found


def link_lines(text):
    lines = []
    for raw in (text or "").replace("\r", "\n").split("\n"):
        raw = raw.strip().strip(",;")
        if not raw or raw.lower() in {"link", "url", "links", "product link", "sku", "asin"}:
            continue
        parts = re.split(r"\s+", raw) if "http" in raw.lower() and any(ch.isspace() for ch in raw) else [raw]
        for part in parts:
            part = part.strip().strip(",;")
            if part:
                lines.append(part)
    return lines


def build_sku_rows(text, prefix):
    rows, skipped, seen = [], [], set()
    for link in link_lines(text):
        code, source = identify_product(link)
        if not code:
            skipped.append({"link": link, "reason": "No Amazon ASIN or eBay item id in this link"})
            continue
        key = f"{source}:{code}"
        if key in seen:
            skipped.append({"link": link, "reason": f"{source} {code} is already in the list"})
            continue
        seen.add(key)
        rows.append({
            "sku": build_sku(code, prefix), "asin": code, "id": code, "source": source, "link": link,
        })
    return rows, skipped


def sku_saved(job):
    path = sku_dir(job) / "sku.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        data = {}
    data.setdefault("prefix", "PNP")
    data.setdefault("links", "")
    data.setdefault("rows", [])
    data.setdefault("skipped", [])
    return data


def sku_info(job):
    saved = sku_saved(job)
    sheet = sku_dir(job) / "output" / "sku_input.xlsx"
    return {
        "prefix": saved["prefix"] or "PNP",
        "links": saved["links"],
        "count": len(saved["rows"]),
        "rows": saved["rows"][:200],
        "skipped": saved["skipped"][:200],
        "output": file_info(sheet, rows=True) if sheet.is_file() else None,
    }


def write_sku_sheet(job, rows):
    sheet = sku_dir(job) / "output" / "sku_input.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SKU"
    ws.append(["SKU", "Link"])
    for row in rows:
        ws.append([row["sku"], row["link"]])
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 80
    wb.save(sheet)
    return sheet


class SkuBody(BaseModel):
    links: str = ""
    prefix: str = "PNP"


@app.post("/api/jobs/{job}/sku/upload")
async def api_sku_upload(job: str, file: UploadFile = File(...)):
    job_dir(job)
    name = Path(file.filename or "").name
    suffix = Path(name).suffix.lower()
    if suffix not in {".xlsx", ".csv"}:
        raise HTTPException(400, "Upload an Excel file (.xlsx) or a CSV.")
    stored = sku_dir(job) / f"upload{suffix}"
    with open(stored, "wb") as out:
        shutil.copyfileobj(file.file, out)
    links = links_from_sheet(stored)
    if not links:
        raise HTTPException(400, "No Amazon or eBay links found. Put the links in a column, or name that column Link.")
    saved = sku_saved(job)
    saved["links"] = "\n".join(links)
    (sku_dir(job) / "sku.json").write_text(json.dumps(saved, indent=1), encoding="utf-8")
    word = "link" if len(links) == 1 else "links"
    return {"message": f"{len(links)} {word} read from {name}. Click Create SKUs when the prefix is right.", "links": saved["links"]}


@app.post("/api/jobs/{job}/sku/create")
def api_sku_create(job: str, body: SkuBody):
    job_dir(job)
    prefix = clean_prefix(body.prefix)
    rows, skipped = build_sku_rows(body.links, prefix)
    if not rows:
        raise HTTPException(400, "No Amazon or eBay product id found. Paste product links, one per line.")
    sheet = write_sku_sheet(job, rows)
    payload = {"prefix": prefix, "links": body.links, "rows": rows, "skipped": skipped}
    (sku_dir(job) / "sku.json").write_text(json.dumps(payload, indent=1), encoding="utf-8")
    if busy_here(job, "scrape"):
        placed = " Product Scrap is running, so its input file was left unchanged."
    else:
        send_sku_to_scrape(job)
        placed = " Product Scrap input is ready: column A is the SKU and column B is the link."
    extra = f" {len(skipped)} links were skipped." if skipped else ""
    word = "SKU" if len(rows) == 1 else "SKUs"
    return {"message": f"{len(rows)} {word} created in {sheet.name}.{extra}{placed}", "count": len(rows), "skipped": len(skipped)}


def send_sku_to_scrape(job):
    sheet = sku_dir(job) / "output" / "sku_input.xlsx"
    if not sheet.is_file():
        raise HTTPException(400, "Create the SKUs first.")
    if busy_here(job, "scrape"):
        raise HTTPException(409, "Product Scrap is running. Wait until it finishes, then send the file again.")
    dest = bp(job, "scrape", "input")
    dest.mkdir(parents=True, exist_ok=True)
    clear_inputs(job, "scrape")
    shutil.copy2(sheet, dest / "input.xlsx")
    count = len(sku_saved(job)["rows"])
    return f"input.xlsx is ready in Product Scrap with {count} SKUs. Column A is the SKU and column B is the link."


@app.post("/api/jobs/{job}/sku/use-scrape")
def api_sku_use_scrape(job: str):
    job_dir(job)
    return {"message": send_sku_to_scrape(job)}


STOCK_DIR = ROOT / "inventory update"
STOCK_TEMPLATE = BOTS_DIR / "4_inventory_update" / "Stock Update File - template.csv"
PRODUCTS_MASTER = ROOT / "master" / "products_master.csv"
STOCK_VENDORS = {"costway": "Costway", "nohra": "Nohra"}
STOCK_READY_VENDORS = {"costway"}
DEFAULT_STOCK_RULES = [
    {"start": 0, "end": 5, "mode": "set", "value": 0},
    {"start": 5, "end": 10, "mode": "set", "value": 1},
    {"start": 10, "end": 20, "mode": "set", "value": 3},
    {"start": 20, "end": 30, "mode": "set", "value": 5},
    {"start": 30, "end": 40, "mode": "set", "value": 6},
    {"start": 40, "end": None, "mode": "divide", "value": 2},
]
SKU_HEADERS = {"sku", "variant sku", "product sku"}
QTY_HEADERS = {"qty", "quantity", "stock", "inventory", "on hand", "available"}


def stock_folder():
    (STOCK_DIR / "output").mkdir(parents=True, exist_ok=True)
    return STOCK_DIR


def stock_settings():
    try:
        data = json.loads((stock_folder() / "settings.json").read_text(encoding="utf-8"))
    except Exception:
        data = {}
    data.setdefault("vendor", "costway")
    rules = data.setdefault("rules", {})
    for vendor in STOCK_VENDORS:
        rules.setdefault(vendor, [dict(rule) for rule in DEFAULT_STOCK_RULES])
    data.setdefault("upload", None)
    data.setdefault("result", None)
    data.setdefault("zero_missing", True)
    return data


def is_costway_sku(sku):
    sku = sku.upper()
    return sku.startswith("COW-") and sku.endswith("-NEW")


def costway_code(sku):
    """Costway sheet SKU inside a Shopify SKU, e.g. COW-73982054-TP10003-New -> TP10003."""
    text = (sku or "").strip()
    if is_costway_sku(text):
        core = text[4:]
        if core.upper().endswith("-NEW"):
            core = core[:-4]
        first, _, rest = core.partition("-")
        return (rest if first.isdigit() and rest else core).upper()
    return text.upper()


def save_stock_settings(data):
    (stock_folder() / "settings.json").write_text(json.dumps(data, indent=1), encoding="utf-8")


def sheet_table(path):
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as handle:
            return list(csv.reader(handle))
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return [list(row) for row in wb.active.iter_rows(values_only=True)]
    finally:
        wb.close()


def parse_qty(value):
    text = cell_text(value).replace(",", "")
    try:
        number = float(text)
    except ValueError:
        return None
    return max(0, int(number))


def read_stock_upload(path):
    """SKU and QTY pairs. Uses columns named SKU and QTY, otherwise column A and column B."""
    table = [row for row in sheet_table(path) if any(cell_text(cell) for cell in row)]
    if not table:
        return [], []
    header = [cell_text(cell).lower() for cell in table[0]]
    sku_col = next((i for i, name in enumerate(header) if name in SKU_HEADERS), None)
    qty_col = next((i for i, name in enumerate(header) if name in QTY_HEADERS), None)
    if sku_col is None or qty_col is None:
        sku_col, qty_col = 0, 1
        first_qty = table[0][1] if len(table[0]) > 1 else None
        body = table if parse_qty(first_qty) is not None else table[1:]
    else:
        body = table[1:]
    items, skipped, seen = [], [], set()
    for row in body:
        sku = cell_text(row[sku_col]) if sku_col < len(row) else ""
        raw = row[qty_col] if qty_col < len(row) else None
        if not sku:
            continue
        qty = parse_qty(raw)
        if qty is None:
            skipped.append({"sku": sku, "reason": f"QTY is not a number: {cell_text(raw) or '(empty)'}"})
            continue
        if sku in seen:
            skipped.append({"sku": sku, "reason": "SKU is in the file more than once. The first row was used."})
            continue
        seen.add(sku)
        items.append({"sku": sku, "qty": qty})
    return items, skipped


def clean_stock_rules(raw):
    rules = []
    for index, rule in enumerate(raw or [], 1):
        start, end, value = rule.get("start"), rule.get("end"), rule.get("value")
        mode = rule.get("mode") if rule.get("mode") in {"set", "divide"} else "set"
        if start in (None, "") and end in (None, "") and value in (None, ""):
            continue
        try:
            start = float(start or 0)
            end = None if end in (None, "") else float(end)
            value = float(value)
        except (TypeError, ValueError):
            raise HTTPException(400, f"Range {index}: From, To and Value must be numbers.")
        if start < 0 or (end is not None and end <= start):
            raise HTTPException(400, f"Range {index}: To must be more than From.")
        if mode == "divide" and value <= 0:
            raise HTTPException(400, f"Range {index}: divide by a number more than 0.")
        if mode == "set" and value < 0:
            raise HTTPException(400, f"Range {index}: Value cannot be below 0.")
        rules.append({"start": start, "end": end, "mode": mode, "value": value})
    if not rules:
        raise HTTPException(400, "Add at least one range.")
    rules.sort(key=lambda rule: rule["start"])
    for before, after in zip(rules, rules[1:]):
        if before["end"] is None or before["end"] > after["start"]:
            raise HTTPException(400, f"Ranges overlap: {fmt_num(before['start'])} and {fmt_num(after['start'])}.")
    return rules


def fmt_num(value):
    return str(int(value)) if float(value).is_integer() else str(value)


def stock_value(qty, rules):
    """From is included and To is not, so 5 to 10 covers 5, 6, 7, 8 and 9."""
    for rule in rules:
        if qty >= rule["start"] and (rule["end"] is None or qty < rule["end"]):
            if rule["mode"] == "divide":
                return int(qty // rule["value"])
            return int(rule["value"])
    return None


def master_products():
    if not PRODUCTS_MASTER.is_file():
        raise HTTPException(400, "master\\products_master.csv was not found.")
    found = {}
    with open(PRODUCTS_MASTER, newline="", encoding="utf-8-sig", errors="replace") as handle:
        for row in csv.DictReader(handle):
            sku = (row.get("SKU") or "").strip()
            if sku:
                found[sku] = {"handle": (row.get("URL handle") or "").strip(), "title": (row.get("Title") or "").strip()}
    return found


def stock_template():
    with open(STOCK_TEMPLATE, newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        headers, rows = list(reader.fieldnames or []), list(reader)
    fixed = {}
    for col in headers:
        values = {(row.get(col) or "").strip() for row in rows} - {""}
        fixed[col] = next(iter(values)) if len(values) == 1 else ""
    return headers, fixed


def stock_info():
    data = stock_settings()
    result = data.get("result") or None
    output = Path(result["output"]) if result and result.get("output") else None
    upload = data.get("upload")
    return {
        "vendor": data["vendor"],
        "vendors": [{"id": key, "name": name, "ready": key in STOCK_READY_VENDORS} for key, name in STOCK_VENDORS.items()],
        "rules": data["rules"],
        "zero_missing": data["zero_missing"],
        "upload": upload,
        "result": result,
        "output": file_info(output, rows=True) if output and output.is_file() else None,
        "folder": str(stock_folder() / "output"),
    }


class StockBody(BaseModel):
    vendor: str = "costway"
    rules: list = []
    zero_missing: bool = True


@app.get("/api/stock")
def api_stock():
    return stock_info()


@app.post("/api/stock/upload")
async def api_stock_upload(file: UploadFile = File(...)):
    name = Path(file.filename or "").name
    suffix = Path(name).suffix.lower()
    if suffix not in {".xlsx", ".csv"}:
        raise HTTPException(400, "Upload an Excel file (.xlsx) or a CSV.")
    stored = stock_folder() / f"upload{suffix}"
    for old in stock_folder().glob("upload.*"):
        old.unlink()
    with open(stored, "wb") as out:
        shutil.copyfileobj(file.file, out)
    items, skipped = read_stock_upload(stored)
    if not items:
        raise HTTPException(400, "No SKU and QTY found. Put SKU in column A and QTY in column B.")
    data = stock_settings()
    data["upload"] = {"name": name, "path": str(stored), "count": len(items), "skipped": len(skipped)}
    save_stock_settings(data)
    extra = f" {len(skipped)} rows were skipped." if skipped else ""
    return {"message": f"{len(items)} SKUs read from {name}.{extra}", "info": stock_info()}


@app.post("/api/stock/rules")
def api_stock_rules(body: StockBody):
    vendor = body.vendor if body.vendor in STOCK_VENDORS else "costway"
    data = stock_settings()
    data["vendor"] = vendor
    data["rules"][vendor] = clean_stock_rules(body.rules)
    data["zero_missing"] = body.zero_missing
    save_stock_settings(data)
    return {"message": f"{STOCK_VENDORS[vendor]} ranges saved.", "info": stock_info()}


@app.post("/api/stock/submit")
def api_stock_submit(body: StockBody):
    vendor = body.vendor if body.vendor in STOCK_VENDORS else "costway"
    if vendor not in STOCK_READY_VENDORS:
        raise HTTPException(400, f"{STOCK_VENDORS[vendor]} logic has not been added yet.")
    rules = clean_stock_rules(body.rules)
    data = stock_settings()
    data["vendor"] = vendor
    data["rules"][vendor] = rules
    data["zero_missing"] = body.zero_missing
    save_stock_settings(data)
    upload = data.get("upload")
    if not upload or not Path(upload["path"]).is_file():
        raise HTTPException(400, "Upload the SKU and QTY file first.")
    items, skipped = read_stock_upload(Path(upload["path"]))
    master = master_products()
    by_code = {}
    for sku, product in master.items():
        if not is_costway_sku(sku):
            continue
        by_code.setdefault(costway_code(sku), []).append((sku, product))
    headers, fixed = stock_template()
    rows, preview, missing, no_rule = [], [], [], []
    matched_shopify = set()
    for item in items:
        hits = by_code.get(costway_code(item["sku"])) or []
        if not hits and item["sku"] in master and is_costway_sku(item["sku"]):
            hits = [(item["sku"], master[item["sku"]])]
        if not hits:
            missing.append(item["sku"])
            continue
        value = stock_value(item["qty"], rules)
        if value is None:
            no_rule.append({"sku": item["sku"], "qty": item["qty"]})
            continue
        for sku, product in hits:
            matched_shopify.add(sku)
            row = dict(fixed)
            row.update({"Handle": product["handle"], "Title": product["title"], "SKU": sku, "On hand (new)": str(value)})
            rows.append(row)
            preview.append({"sku": sku, "handle": product["handle"], "qty": item["qty"], "value": value})
    zeroed = []
    if vendor == "costway" and body.zero_missing:
        in_file = {costway_code(item["sku"]) for item in items} | {costway_code(item["sku"]) for item in skipped}
        for sku, product in master.items():
            if sku in matched_shopify or not is_costway_sku(sku) or costway_code(sku) in in_file:
                continue
            row = dict(fixed)
            row.update({"Handle": product["handle"], "Title": product["title"], "SKU": sku, "On hand (new)": "0"})
            rows.append(row)
            zeroed.append({"sku": sku, "handle": product["handle"]})
    if not rows:
        raise HTTPException(400, f"No SKU from {upload['name']} was found in products_master.csv.")
    stamp = datetime.now().strftime("%Y-%m-%d %H%M")
    output = stock_folder() / "output" / f"Stock Update File - {STOCK_VENDORS[vendor]} - {stamp}.csv"
    with open(output, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    data["result"] = {
        "vendor": vendor, "output": str(output), "count": len(rows), "time": time.time(),
        "rows": preview[:300], "missing": missing[:300], "missing_count": len(missing),
        "no_rule": no_rule[:300], "skipped": skipped[:300],
        "zeroed": zeroed[:300], "zeroed_count": len(zeroed),
    }
    save_stock_settings(data)
    parts = [f"{len(rows)} products written to {output.name}."]
    if zeroed:
        parts.append(f"{len(zeroed)} Costway SKUs from the master were not in the file and were set to 0.")
    if missing:
        parts.append(f"{len(missing)} SKUs were not in products_master.csv.")
    if no_rule:
        parts.append(f"{len(no_rule)} SKUs had a QTY outside every range.")
    return {"message": " ".join(parts), "info": stock_info()}


REVIEW_FIELDS = [
    "title", "body", "rating", "review_date", "reviewer_name", "product_id", "product_handle", "sku",
]


def save_section_reviews(job, rows):
    """Keep each section's reviews with that section's other files."""
    plan = load_plan(job)
    sections = (plan or {}).get("sections") or []
    if not sections or not rows:
        return 0
    saved = 0
    for index in range(len(sections)):
        skus = set(section_skus(job, plan, index))
        kept = [row for row in rows if (row.get("sku") or "").strip() in skus]
        if not kept:
            continue
        folder = auto_dir(job) / "output" / f"section_{index + 1:03d}"
        folder.mkdir(parents=True, exist_ok=True)
        with (folder / "reviews output.csv").open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=REVIEW_FIELDS, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(kept)
        saved += 1
    return saved


def write_reviews_output(job, rows):
    sheet = review_paths(job)["sheet"]
    sheet.parent.mkdir(parents=True, exist_ok=True)
    with open(sheet, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=REVIEW_FIELDS)
        writer.writeheader()
        writer.writerows(rows)
    return save_section_reviews(job, rows)


@app.get("/api/img")
def api_img(path: str):
    p = inside(path, JOBS)
    if not p.is_file() or p.suffix.lower() not in IMAGE_EXTS:
        raise HTTPException(404, "Image not found.")
    return FileResponse(p, headers={"Cache-Control": "max-age=60"})


def _backfill_masters():
    try:
        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))
        import master_store
        master_store.backfill(JOBS, print)
    except Exception as error:
        print(f"Master files were not updated from older jobs: {error}")


threading.Thread(target=_backfill_masters, name="master-backfill", daemon=True).start()


def _start_drive_backup():
    try:
        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))
        import drive_backup
        drive_backup.start()
    except Exception as error:
        print(f"Drive backup did not start: {error}")


class NoCacheStatic(StaticFiles):
    """The page stays open for hours, so the browser must not keep an old app.js."""

    async def get_response(self, path, scope):
        response = await super().get_response(path, scope)
        response.headers["Cache-Control"] = "no-store"
        return response


app.mount("/", NoCacheStatic(directory=Path(__file__).parent / "static", html=True), name="static")


if __name__ == "__main__":
    import uvicorn
    import webbrowser

    _start_drive_backup()
    port = int(os.environ.get("DASHBOARD_PORT", 8000))
    threading.Timer(1.5, lambda: webbrowser.open(f"http://localhost:{port}")).start()
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")
