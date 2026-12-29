"""Shared master files for every job.

Job folders keep their own SEO CSV and scrape workbook. These files collect copies:

- master/products_master.csv  Shopify rows for every SEO product (new products are appended)
- master/scrap_master.xlsx    complete scraped products (new rows are appended)
- master/source_links.csv     eBay link for each SEO SKU, taken from the scrape sheet
"""
import csv
import os
import re
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

try:
    import msvcrt
except ImportError:
    msvcrt = None

PRODUCTS_NAME = "products_master.csv"
SCRAP_NAME = "scrap_master.xlsx"
LINKS_NAME = "source_links.csv"
LINK_HEADER = ["SKU", "Source Link", "Job", "Date added"]

_link_cache = {"key": None, "links": {}}


def master_dir():
    return Path(os.environ.get("BOT_MASTER_DIR") or Path(__file__).resolve().parent / "master")


def _products_path():
    return master_dir() / PRODUCTS_NAME


def _scrap_path():
    return master_dir() / SCRAP_NAME


def _links_path():
    return master_dir() / LINKS_NAME


@contextmanager
def _lock():
    """One writer at a time, so a bot and a backfill cannot append the same product twice."""
    master_dir().mkdir(parents=True, exist_ok=True)
    fh = open(master_dir() / ".lock", "a+b")
    fh.seek(0)
    if fh.read(1) != b"1":
        fh.seek(0)
        fh.write(b"1")
        fh.flush()
    fh.seek(0)
    locked = False
    try:
        if msvcrt is not None:
            while True:
                try:
                    msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
                    locked = True
                    break
                except OSError:
                    time.sleep(0.2)
        yield
    finally:
        if locked:
            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
        fh.close()


def _read_csv(path):
    if not path.is_file() or path.stat().st_size == 0:
        return [], []
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        header = next(reader, [])
        return header, [row for row in reader if row]


def _append_csv(path, header, rows):
    new = not path.is_file() or path.stat().st_size == 0
    with open(path, "a", newline="", encoding="utf-8-sig" if new else "utf-8") as f:
        writer = csv.writer(f)
        if new:
            writer.writerow(header)
        writer.writerows(rows)


def _write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


def _sku_index(header):
    for i, name in enumerate(header):
        if str(name).strip().lower() == "sku":
            return i
    return 9


def _product_groups(rows):
    """A product starts on the row that has a title. Following image rows belong to it."""
    groups, current = [], []
    for row in rows:
        if row and str(row[0]).strip():
            if current:
                groups.append(current)
            current = [list(row)]
        elif current:
            current.append(list(row))
    if current:
        groups.append(current)
    return groups


def _known_skus(header, rows):
    if not header:
        return set()
    index = _sku_index(header)
    found = set()
    for row in rows:
        if len(row) > index and str(row[0]).strip() and str(row[index]).strip():
            found.add(str(row[index]).strip())
    return found


def _align(rows, source_header, dest_header):
    index = {name: i for i, name in enumerate(source_header)}
    aligned = []
    for row in rows:
        aligned.append([
            row[index[name]] if name in index and index[name] < len(row) else ""
            for name in dest_header
        ])
    return aligned


def _cell(value):
    return "" if value is None else str(value)


def read_sheet(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = wb.active.iter_rows(values_only=True)
        header = [_cell(h).strip() for h in next(rows, [])]
        data = []
        width = len(header)
        for values in rows:
            if not values or not any(v not in (None, "") for v in values):
                continue
            item = {}
            for i in range(min(width, len(values))):
                if header[i]:
                    item[header[i]] = _cell(values[i])
            data.append(item)
        return [h for h in header if h], data
    finally:
        wb.close()


def _scrape_sources(scrape_file):
    paths = []
    if scrape_file:
        wanted = Path(scrape_file)
        folder = wanted.parent
        if folder.is_dir():
            found = [wanted] if wanted.is_file() else []
            found += [
                path for path in folder.glob("output_*.xlsx")
                if "_before_resume_" not in path.name and not path.name.startswith("~$")
            ]
            found.sort(key=lambda path: path.stat().st_mtime, reverse=True)
            paths.extend(found)
    master = _scrap_path()
    if master.is_file():
        paths.append(master)
    return paths


def lookup_links(scrape_file):
    """SKU -> eBay link. The job scrape file wins; the master scrap file fills any gap."""
    paths = [path for path in _scrape_sources(scrape_file) if path.is_file()]
    key = tuple((str(path), path.stat().st_mtime) for path in paths)
    if _link_cache["key"] == key:
        return _link_cache["links"]
    links = {}
    for path in paths:
        try:
            header, rows = read_sheet(path)
        except Exception:
            continue
        if "SKU" not in header or "Link" not in header:
            continue
        for row in rows:
            sku = str(row.get("SKU") or "").strip()
            link = str(row.get("Link") or "").strip()
            if sku and link and sku not in links:
                links[sku] = link
    _link_cache["key"] = key
    _link_cache["links"] = links
    return links


def _flush_pending_links(log):
    path = _links_path()
    pending = path.with_name("source_links_pending.csv")
    header, rows = _read_csv(pending)
    if not rows:
        return
    dest_header, existing = _read_csv(path)
    if not dest_header:
        dest_header = header or list(LINK_HEADER)
    known = {str(row[0]).strip() for row in existing if row and str(row[0]).strip()}
    fresh = []
    for row in rows:
        sku = str(row[0]).strip() if row else ""
        if not sku or sku in known:
            continue
        known.add(sku)
        while len(row) < len(dest_header):
            row.append("")
        fresh.append(row[:len(dest_header)])
    if fresh:
        _append_csv(path, dest_header, fresh)
    pending.unlink()
    log(f"  {len(fresh)} pending source link(s) moved into {LINKS_NAME}")


def _record_links(skus, job, scrape_file, log, announce):
    if not skus:
        return
    links = lookup_links(scrape_file)
    path = _links_path()
    pending = path.with_name("source_links_pending.csv")
    try:
        _flush_pending_links(log)
    except PermissionError:
        pass
    header, rows = _read_csv(path)
    if not header:
        header = list(LINK_HEADER)
    _, pending_rows = _read_csv(pending)
    by_sku = {}
    for index, row in enumerate(rows):
        sku = str(row[0]).strip() if row else ""
        if sku and sku not in by_sku:
            by_sku[sku] = index
    pending_skus = {str(row[0]).strip() for row in pending_rows if row and str(row[0]).strip()}
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    fresh = []
    changed = False
    for sku in skus:
        link = links.get(sku, "")
        if sku in by_sku:
            row = rows[by_sku[sku]]
            if link and (len(row) < 2 or not str(row[1]).strip()):
                while len(row) < 4:
                    row.append("")
                row[1] = link
                changed = True
            continue
        if sku in pending_skus:
            continue
        fresh.append([sku, link, job, now])
    try:
        if changed:
            _write_csv(path, header, rows)
        if fresh:
            _append_csv(path, header, fresh)
    except PermissionError:
        if fresh:
            _append_csv(pending, header, fresh)
            log(f"  {path.name} is open in Excel - {len(fresh)} source link(s) kept in {pending.name}")
        else:
            log(f"  {path.name} is open in Excel - source links will be added when it is closed")
        return
    if fresh:
        log(f"  Source links: {len(fresh)} SKU(s) saved in {path.name}")
    missing = [sku for sku in announce if sku not in links]
    if missing:
        log(f"  No eBay link found in the scrape file for: {', '.join(missing)}")


def _flush_pending_products(log):
    pending = _products_path().with_name("products_master_pending.csv")
    header, rows = _read_csv(pending)
    if not rows:
        return
    _append_csv(_products_path(), header, rows)
    pending.unlink()
    log(f"  {len(rows)} pending row(s) moved into {PRODUCTS_NAME}")


def append_products(rows, header, job="", scrape_file="", log=print):
    """Append SEO products whose SKU is not in the master yet, then store each SKU's eBay link."""
    if not rows or not header:
        return 0
    with _lock():
        try:
            _flush_pending_products(log)
        except PermissionError:
            pass
        dest = _products_path()
        dest_header, existing = _read_csv(dest)
        if not dest_header:
            dest_header = list(header)
        pending_header, pending_rows = _read_csv(dest.with_name("products_master_pending.csv"))
        known = _known_skus(dest_header, existing)
        known |= _known_skus(pending_header, pending_rows)
        source_index = _sku_index(header)
        fresh_rows, fresh_skus, seen = [], [], []
        for group in _product_groups(rows):
            sku = str(group[0][source_index]).strip() if len(group[0]) > source_index else ""
            if sku and sku not in seen:
                seen.append(sku)
            if not sku or sku in known:
                continue
            known.add(sku)
            fresh_skus.append(sku)
            fresh_rows.extend(_align(group, header, dest_header))
        if fresh_rows:
            try:
                _append_csv(dest, dest_header, fresh_rows)
                log(f"  Master products: {len(fresh_skus)} new product(s) appended to {PRODUCTS_NAME}")
            except PermissionError:
                _append_csv(dest.with_name("products_master_pending.csv"), dest_header, fresh_rows)
                log(f"  {PRODUCTS_NAME} is open in Excel - {len(fresh_skus)} product(s) kept in "
                    f"products_master_pending.csv and moved when it is closed")
        _record_links(seen, job, scrape_file, log, fresh_skus)
        return len(fresh_skus)


def sync_csv(path, job="", scrape_file="", log=print):
    """Copy any products already stored in a job CSV into the master files."""
    header, rows = _read_csv(Path(path))
    return append_products(rows, header, job, scrape_file, log)


def link_key(link):
    """Same product even when the URL has different tracking text."""
    text = str(link or "").strip()
    if not text:
        return ""
    amazon = re.search(r"/(?:dp|gp/product|gp/aw/d)/([A-Z0-9]{10})", text, re.I)
    if amazon and "amazon." in text.lower():
        host = re.search(r"https?://([^/]+)", text, re.I)
        return f"amazon:{(host.group(1).lower() if host else '')}:{amazon.group(1).upper()}"
    ebay = re.search(r"/itm/(?:[^/?#]*/)?(\d{9,14})", text, re.I)
    if ebay:
        return f"ebay:{ebay.group(1)}"
    return text.split("?")[0].rstrip("/").lower()


def append_scrap(headers, rows, job="", log=print):
    """Append complete scraped products. A link already in the master is not added again."""
    rows = list(rows or [])
    headers = [h for h in (headers or []) if h]
    if not rows or not headers:
        return 0
    if "Job" not in headers:
        headers = headers + ["Job"]
    added = 0
    with _lock():
        path = _scrap_path()
        created = not path.is_file()
        wb = None
        try:
            if created:
                wb = Workbook()
                ws = wb.active
                ws.title = "Products"
                ws.append(headers)
                for cell in ws[1]:
                    cell.font = Font(bold=True)
                ws.freeze_panes = "C2"
                head = list(headers)
            else:
                wb = load_workbook(path)
                ws = wb.active
                head = [str(cell.value or "") for cell in ws[1]]
                while head and head[-1] == "":
                    head.pop()
                for name in headers:
                    if name not in head:
                        head.append(name)
                        ws.cell(1, len(head), name).font = Font(bold=True)
            if "SKU" not in head or "Link" not in head:
                log("  Master scrap was not updated: SKU or Link column is missing")
                return 0
            sku_at, link_at = head.index("SKU"), head.index("Link")
            known_pairs, known_links = set(), set()
            for values in list(ws.iter_rows(min_row=2, values_only=True)):
                sku = str(values[sku_at] or "") if values and sku_at < len(values) else ""
                link = str(values[link_at] or "") if values and link_at < len(values) else ""
                if sku:
                    known_pairs.add((sku, link))
                key = link_key(link)
                if key:
                    known_links.add(key)
            added = 0
            for row in rows:
                item = dict(row)
                item["Job"] = job
                sku = str(item.get("SKU") or "")
                link = str(item.get("Link") or "")
                key = link_key(link)
                if not sku or (sku, link) in known_pairs or (key and key in known_links):
                    continue
                known_pairs.add((sku, link))
                if key:
                    known_links.add(key)
                ws.append([str(item.get(name) or "")[:32000] for name in head])
                added += 1
            if added:
                wb.save(path)
        except PermissionError:
            log(f"  {SCRAP_NAME} is open in Excel. Close it and the new products will be added on the next save.")
            return 0
        finally:
            if wb is not None:
                wb.close()
    if added:
        log(f"  Master scrap: {added} new row(s) appended to {SCRAP_NAME}")
    _link_cache["key"] = None
    return added


def backfill(jobs_root, log=print):
    """Copy products already saved in every job into the three master files."""
    root = Path(jobs_root)
    if not root.is_dir():
        return
    jobs = [path for path in root.iterdir() if path.is_dir() and not path.name.startswith("_")]
    for job in jobs:
        for relative in ("product scrap/output/output.xlsx", "1_scrape/output/output.xlsx", "amazon_scrape/output/output.xlsx"):
            scrap = job / relative
            if not scrap.is_file():
                continue
            try:
                headers, rows = read_sheet(scrap)
                append_scrap(headers, rows, job.name, log)
            except Exception as error:
                log(f"  Master scrap skipped for {job.name} ({relative}): {error}")
    for job in jobs:
        scrap = job / "1_scrape" / "output" / "output.xlsx"
        folder = job / "3_seo" / "output"
        for name in ("products_output.csv", "products_output_pending.csv"):
            path = folder / name
            if not path.is_file():
                continue
            try:
                sync_csv(path, job.name, str(scrap), log)
            except Exception as error:
                log(f"  Master products skipped for {job.name}: {error}")
