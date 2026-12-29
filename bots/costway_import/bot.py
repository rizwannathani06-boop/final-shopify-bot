"""Costway sheet import.

The file is already scraped and already has SKUs. This does not open Costway and does not
create SKUs. It downloads the image URLs already in the sheet, then writes output.xlsx in the
same Products layout the later steps already use.

Price columns:
  Updated Price -> Price (vendor cost; SEO stores this as Cost per item)
  Sale Price    -> Sale Price (SEO keeps this as the selling Price, no calculator)
  RRP           -> RRP (SEO stores this as Compare-at price)
  Price         -> Source Price (kept so it is not lost; not used as cost, price, or compare-at)
"""
import hashlib
import html
import json
import os
import re
import socket
import shutil
import ssl
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(BASE))
import master_store  # noqa: E402

INPUT_FILE = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "input.xlsx"
OUTPUT_FILE = Path(os.environ.get("BOT_OUTPUT_FILE") or BASE / "output.xlsx")
IMAGES_DIR = Path(os.environ.get("BOT_IMAGES_DIR") or BASE / "images")

FIXED_COLS = [
    "SKU", "Link", "Status", "Item Number", "Variation ID", "Variation Stock", "Variation Note",
    "Title", "Price", "Shipping", "Seller", "Condition", "Category", "Image Count",
    "Images Downloaded", "Images Folder", "Image Links",
]
TAIL_COLS = [
    "Description Features", "Description Specification", "Description Package Included",
    "Description Note", "Description Tables", "Description Full Text",
]
EXTRA_COLS = [
    "UPC", "Sale Price", "RRP", "Source Price", "Updated Inventory", "QTY", "Weight", "Description HTML",
]
HEADERS = FIXED_COLS + TAIL_COLS + EXTRA_COLS
WIDE = set(TAIL_COLS + ["Image Links", "Title", "Description HTML"])


def progress(done, total, item=""):
    print("@@PROGRESS " + json.dumps({"done": done, "total": total, "item": item}), flush=True)


def norm(name):
    return re.sub(r"[^a-z0-9]+", " ", str(name or "").strip().lower()).strip()


def safe_name(name):
    name = re.sub(r"\s*\(TEST\)\s*$", "", str(name), flags=re.I)
    return re.sub(r'[<>:"/\\|?*\s]+', "_", name).strip("._") or "NO_SKU"


def money(value):
    text = re.sub(r"[^\d.]", "", str(value or ""))
    if not text or text == ".":
        return ""
    try:
        return f"{float(text):.2f}"
    except ValueError:
        return text


def plain_text(raw):
    text = str(raw or "")
    text = re.sub(r"(?i)<\s*br\s*/?\s*>", "\n", text)
    text = re.sub(r"(?i)</\s*(p|div|h[1-6]|li|tr)\s*>", "\n", text)
    text = re.sub(r"(?i)<\s*li[^>]*>", "- ", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = html.unescape(text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def section(text, start, stops):
    match = re.search(start, text, re.I)
    if not match:
        return ""
    rest = text[match.end():]
    ends = [found.start() for stop in stops if (found := re.search(stop, rest, re.I))]
    body = rest[:min(ends)] if ends else rest
    return body.strip(" \n:-")


def read_table(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        raise SystemExit(f"{path.name} is empty.")
    head = [norm(cell) for cell in rows[0]]
    return head, rows[1:]


def column(head, *names):
    wanted = {norm(name) for name in names}
    for index, name in enumerate(head):
        if name in wanted:
            return index
    return None


def image_columns(head):
    found = []
    for index, name in enumerate(head):
        match = re.fullmatch(r"image\s*(\d+)", name)
        if match:
            found.append((int(match.group(1)), index))
    return [index for _, index in sorted(found)]


def cell(row, index):
    if index is None or index >= len(row) or row[index] in (None, ""):
        return ""
    return row[index]


def internet_ok():
    for host, port in (("1.1.1.1", 53), ("8.8.8.8", 53), ("www.google.com", 443)):
        try:
            socket.create_connection((host, port), timeout=5).close()
            return True
        except OSError:
            continue
    return False


def wait_for_internet():
    """When the connection drops, wait here (as long as it takes) instead of saving a product without images."""
    if internet_ok():
        return
    print("  No internet - waiting for the connection to come back (the run continues by itself)...", flush=True)
    while not internet_ok():
        time.sleep(15)
    print("  Internet is back - continuing.", flush=True)


def fetch(url):
    """One image: up to 5 tries; a dropped connection is waited out. A missing image (404/403/410) is not retried."""
    last = None
    for attempt in range(1, 6):
        wait_for_internet()
        try:
            request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(request, timeout=60, context=ssl._create_unverified_context()) as response:
                return response.read()
        except urllib.error.HTTPError as error:
            last = error
            if error.code in (403, 404, 410):
                break
        except Exception as error:
            last = error
        time.sleep(3 * attempt)
    raise last


PLACEHOLDER_MD5 = {"9f1d131e4c65976035a92fbeaf0a8a75"}  # the grey "Costway" logo shown when a product has no photos
SKIPPED_FILE = OUTPUT_FILE.parent / "skipped_no_images.csv"


def drop_placeholders(sku, folder):
    """Delete the supplier's logo placeholder images. Returns how many real photos are left.
    A product whose images are all one and the same file is a placeholder too (its hash is remembered)."""
    files = [p for p in folder.iterdir() if p.is_file()] if folder.is_dir() else []
    sums = {p: hashlib.md5(p.read_bytes()).hexdigest() for p in files}
    if len(files) >= 3 and len(set(sums.values())) == 1:
        PLACEHOLDER_MD5.update(sums.values())
    bad = [p for p, h in sums.items() if h in PLACEHOLDER_MD5]
    for p in bad:
        p.unlink()
    if bad:
        print(f"  {len(bad)} placeholder image(s) (Costway logo, no product photo) removed")
    return len(files) - len(bad)


def skipped_skus():
    if not SKIPPED_FILE.is_file():
        return set()
    return {line.split(",")[0].strip() for line in SKIPPED_FILE.read_text(encoding="utf-8-sig").splitlines()[1:] if line.strip()}


def skip_product(sku, title, folder, reason):
    shutil.rmtree(folder, ignore_errors=True)
    new = not SKIPPED_FILE.is_file()
    with SKIPPED_FILE.open("a", encoding="utf-8-sig") as out:
        if new:
            out.write("SKU,Title,Reason\n")
        out.write(f"{sku},\"{str(title).replace(chr(34), chr(39))}\",{reason}\n")
    print(f"  SKIPPED {sku}: {reason} - not added to output.xlsx (listed in {SKIPPED_FILE.name})")


def download_images(sku, urls):
    folder = IMAGES_DIR / safe_name(sku)
    folder.mkdir(parents=True, exist_ok=True)
    saved = 0
    for number, url in enumerate(urls, 1):
        ext = Path(url.split("?")[0]).suffix.lower()
        if ext not in {".jpg", ".jpeg", ".png", ".webp", ".gif"}:
            ext = ".jpg"
        target = folder / f"{safe_name(sku)}-{number}{ext}"
        if target.exists() and target.stat().st_size > 0:
            saved += 1
            continue
        try:
            target.write_bytes(fetch(url))
            saved += 1
        except Exception as error:
            print(f"  Image {number} failed to download: {error}")
    return saved, folder


def load_done(path):
    if not path.is_file():
        return []
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            rows = list(wb.active.iter_rows(values_only=True))
        finally:
            wb.close()
    except Exception:
        return []
    if not rows:
        return []
    head = [str(cell or "").strip() for cell in rows[0]]
    done = []
    for values in rows[1:]:
        item = {}
        for index, name in enumerate(head):
            if not name or index >= len(values) or values[index] in (None, ""):
                continue
            item[name] = str(values[index])
        if str(item.get("SKU") or "").strip():
            done.append(item)
    return done


def save_sheet(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(HEADERS)
    for item in ws[1]:
        item.font = Font(bold=True)
    for row in rows:
        ws.append([str(row.get(name, "") or "")[:32000] for name in HEADERS])
    for index, name in enumerate(HEADERS, 1):
        ws.column_dimensions[get_column_letter(index)].width = 60 if name in WIDE else 22
    for row in ws.iter_rows(min_row=2):
        for item in row:
            item.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path)
    except PermissionError:
        alt = path.with_name(f"{path.stem}_open.xlsx")
        wb.save(alt)
        print(f"  {path.name} is open in Excel, so the data was saved to {alt.name} instead")


def build_row(head, source, saved, folder, urls):
    description = plain_text(cell(source, column(head, "description html")))
    features = section(description, r"bullet points?\s*:?", [r"\nspecifications?\s*:?", r"\npackage includes?\s*:?"])
    specs = section(description, r"specifications?\s*:?", [r"\npackage includes?\s*:?", r"\nbullet points?\s*:?"])
    package = section(description, r"package includes?\s*:?", [r"\nis assembly required\b"])
    sku = str(cell(source, column(head, "sku"))).strip()
    return {
        "SKU": sku,
        "Link": str(cell(source, column(head, "link"))),
        "Status": "OK",
        "Title": str(cell(source, column(head, "title"))),
        "Price": money(cell(source, column(head, "updated price"))),
        "Condition": "New",
        "Category": str(cell(source, column(head, "category"))),
        "Image Count": len(urls),
        "Images Downloaded": f"{saved}/{len(urls)}",
        "Images Folder": str(folder),
        "Image Links": "\n".join(urls),
        "Description Features": features,
        "Description Specification": specs,
        "Description Package Included": package,
        "Description Full Text": description,
        "UPC": str(cell(source, column(head, "upc"))),
        "Sale Price": money(cell(source, column(head, "sale price"))),
        "RRP": money(cell(source, column(head, "rrp"))),
        "Source Price": money(cell(source, column(head, "price"))),
        "Updated Inventory": str(cell(source, column(head, "updated inventory", "updated ivnentory"))),
        "QTY": str(cell(source, column(head, "qty"))),
        "Weight": str(cell(source, column(head, "weight"))),
        "Description HTML": str(cell(source, column(head, "description html"))),
    }


def main():
    if not INPUT_FILE.is_file():
        raise SystemExit(f"Input file was not found: {INPUT_FILE}")
    head, data = read_table(INPUT_FILE)
    missing = [name for name in ("sku", "updated price", "sale price", "rrp") if column(head, name) is None]
    images = image_columns(head)
    if missing or not images:
        raise SystemExit(
            "This is not a Costway sheet. It needs SKU, Updated Price, Sale Price, RRP, "
            "and Image - 01 onwards. Missing: "
            + ", ".join(missing + ([] if images else ["Image - 01"]))
        )
    rows_in = []
    for source in data:
        sku = str(cell(source, column(head, "sku"))).strip()
        if sku:
            rows_in.append(source)
    print(f"Costway file: {INPUT_FILE.name} | {len(rows_in)} products | SKUs kept from the sheet")
    done = load_done(OUTPUT_FILE)
    have = {str(row.get("SKU") or "").strip() for row in done}
    skip = skipped_skus()
    if have:
        print(f"Keeping {len(have)} product(s) already in {OUTPUT_FILE.name}")
    for number, source in enumerate(rows_in, 1):
        sku = str(cell(source, column(head, "sku"))).strip()
        if sku in have:
            print(f"[{number}/{len(rows_in)}] {sku} | already in output.xlsx")
            progress(number, len(rows_in), sku)
            continue
        urls = []
        for index in images:
            url = str(cell(source, index)).strip()
            if url.lower().startswith("http"):
                urls.append(url)
        if sku in skip:
            print(f"[{number}/{len(rows_in)}] {sku} | skipped before (no product photos)")
            progress(number, len(rows_in), sku)
            continue
        print(f"[{number}/{len(rows_in)}] {sku} | {len(urls)} images")
        saved, folder = download_images(sku, urls)
        if urls and saved:
            real = drop_placeholders(sku, folder)
            if real == 0:
                skip_product(sku, cell(source, column(head, "title")), folder, "only Costway placeholder images")
                skip.add(sku)
                progress(number, len(rows_in), sku)
                continue
            saved = real
        print(f"  images saved: {saved}/{len(urls)} -> {folder}")
        done.append(build_row(head, source, saved, folder, urls))
        have.add(sku)
        save_sheet(OUTPUT_FILE, done)
        progress(number, len(rows_in), sku)
    master_store.append_scrap(HEADERS, done, os.environ.get("BOT_JOB", ""), print)
    print(f"Done: {len(done)} products written to {OUTPUT_FILE.name}")


if __name__ == "__main__":
    main()
