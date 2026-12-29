"""Claude -> Shopify CSV bot.

For every batch xlsx: opens a new chat in the Claude project, attaches the batch,
uploads each SKU's images when Claude asks, parses the final result and appends it
to the output CSV (1 main row + 1 row per extra image), then types "next".
"""
import csv
import datetime
import json
import os
import re
import threading
import shutil
import sys
import time
import traceback
from pathlib import Path

import openpyxl

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent.parent))
import image_api  # noqa: E402
import master_store  # noqa: E402
import weights  # noqa: E402
import shopify_category  # noqa: E402
import product_type  # noqa: E402
import color  # noqa: E402
import type_map  # noqa: E402
from desktop_chat import DesktopChat, DesktopClosed  # noqa: E402

WORK = Path(os.environ.get("BOT_WORK_DIR") or HERE)  # log, output CSV, debug
WORK.mkdir(parents=True, exist_ok=True)
CFG = json.loads((HERE / "config.json").read_text(encoding="utf-8"))
CFG["batch_folder"] = os.environ.get("BOT_BATCH_DIR") or CFG["batch_folder"]
CFG["images_root"] = os.environ.get("BOT_IMAGES_DIR") or CFG["images_root"]
LOG_FILE = WORK / "bot_log.txt"
ALL_SKUS = set()  # every OK SKU across the batches, for progress


STOP_EXIT_CODE = 4


ALL_ORDER = []  # the same SKUs in batch order


def progress(state, item=""):
    done_set = set(state["done"])
    done = len(ALL_SKUS & done_set)
    last = next((s for s in reversed(state["done"]) if s in ALL_SKUS), "")
    nxt = next((s for s in ALL_ORDER if s not in done_set), "")
    print("@@PROGRESS " + json.dumps({"done": done, "total": len(ALL_SKUS), "item": item,
                                      "last": last, "next": nxt}), flush=True)


def status(state, message="", until=None):
    print("@@STATUS " + json.dumps({"state": state, "until": until, "message": message}), flush=True)


class NetworkLost(Exception):
    pass


def internet_ok():
    import socket
    for host, port in (("claude.ai", 443), ("8.8.8.8", 53), ("1.1.1.1", 443)):
        try:
            socket.create_connection((host, port), timeout=5).close()
            return True
        except OSError:
            continue
    return False


def wait_for_internet():
    """Pause while the connection is down; the dashboard shows 'No internet - waiting'."""
    if internet_ok():
        return
    log("The internet connection is down. The bot is paused and continues when it is back...")
    status("offline", "No internet connection. The bot is paused and continues automatically "
                      "from the last saved product when the connection is back.")
    while not internet_ok():
        time.sleep(5)
    log("The internet connection is back.")
    status("running")


def browser_closed(error):
    text = f"{type(error).__name__} {error}".lower()
    return any(s in text for s in ("targetclosederror", "has been closed", "target closed", "browser closed",
                                   "connection closed", "browser has disconnected", "econnrefused"))


def stop_run(reason):
    """Stop the whole run. The output CSV holds every finished product, so Resume continues after it."""
    log(f"STOPPED: {reason}")
    status("stopped", reason)
    raise SystemExit(STOP_EXIT_CODE)


def log(*parts):
    """Print a timestamped line and append it to bot_log.txt."""
    line = f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {' '.join(str(p) for p in parts)}"
    sys.stdout.write(line + "\n")
    sys.stdout.flush()
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


class ImagesNotFound(Exception):
    pass

TEMPLATE_CSV = HERE / CFG["template_csv"]
OUTPUT_CSV = WORK / CFG["output_csv"]
RENAMED_DIR = Path(os.environ.get("BOT_RENAMED_DIR") or HERE / "renamed_images")
DEBUG_DIR = WORK / "debug"
JOB_DIR = WORK.parents[1]  # jobs/<job>: the folder Claude Desktop is allowed to read
REPLY_FILE = WORK / "claude_reply.md"  # Claude Desktop saves each whole answer here; the bot reads it
BLANK_COLS = set(CFG["blank_columns"])  # 1-based column numbers forced to blank

# col numbers of the 61-column table (1-based)
C_TITLE, C_HANDLE, C_DESC, C_SKU = 1, 2, 3, 10
C_VENDOR, C_TYPE, C_TAX = 4, 6, 24
VENDOR = CFG.get("vendor", "Pretty and Practical")
C_IMG_URL, C_IMG_POS, C_IMG_ALT = 37, 38, 39
C_COST = 23
C_PRICE = 21
C_COMPARE = 22
SHEET_PRICE = {}  # SKU -> supplier price from the batch sheet
SHEET_SALE = {}  # Costway only: SKU -> selling price (Sale Price). Empty for eBay and Amazon.
SHEET_RRP = {}  # Costway only: SKU -> compare-at price (RRP). Empty for eBay and Amazon.
SHEET_WEIGHT = {}  # SKU -> (shipping weight kg, specs text, sheet title) for the weight rules in weights.py
CALC = {}  # Tax %, Fees, Margin read from the calculator file


def load_calculator():
    """Read Tax %, Fees and Margin from the calculator xlsx (row 2), so changing them there changes the bot too."""
    path = HERE / CFG["calculator_file"]
    ws = openpyxl.load_workbook(path, data_only=True).active
    head = [str(c.value).strip().lower() if c.value is not None else "" for c in ws[1]]
    try:
        for key, col in (("tax", "tax %"), ("fees", "fees"), ("margin", "margin")):
            CALC[key] = float(ws.cell(row=2, column=head.index(col) + 1).value)
    except (ValueError, TypeError):
        raise SystemExit(f"{path.name}: could not read 'Tax %', 'Fees' and 'Margin' from row 2")
    log(f"calculator loaded: tax {CALC['tax']}, fees {CALC['fees']}, margin {CALC['margin']}")


def post_price(vendor_price):
    """Same formulas as the calculator file: tax = A/B, D = tax + A, Post Price = D / (100 - (margin + fees)) * 100."""
    a = float(vendor_price)
    tax = a / CALC["tax"]
    d = tax + a
    return round(d / (100 - (CALC["margin"] + CALC["fees"])) * 100, 2)

EXTRACT_JS = """
() => {
  const nodes = document.querySelectorAll('[data-testid="transcript-row"][data-perf-row="assistant"]');
  if (!nodes.length) return null;
  const root = nodes[nodes.length - 1];
  const out = [];
  root.querySelectorAll('h1,h2,h3,h4,h5,h6,p,table,pre').forEach(el => {
    if (el.tagName !== 'TABLE' && el.parentElement.closest('table,pre')) return;
    if (el.tagName === 'TABLE') {
      out.push({t: 'table', rows: [...el.querySelectorAll('tr')].map(
        tr => [...tr.querySelectorAll('th,td')].map(c => c.innerText.trim()))});
    } else if (el.tagName === 'PRE') {
      const code = el.querySelector('code');
      out.push({t: 'pre', text: (code ? code.textContent : el.innerText)});
    } else {
      out.push({t: 'text', text: el.innerText.trim()});
    }
  });
  // transcript rows are virtualised, so count rows by their absolute index instead
  return {text: root.innerText, blocks: out, count: Number(root.closest('[data-testid="transcript-row"]').dataset.index),
          streaming: root.dataset.perfRowStreaming === 'true'};
}
"""


# ----------------------------------------------------------------- parsing
def clean_value(v):
    v = v.strip()
    low = v.lower().strip("()[] ")
    if low.startswith(("blank", "empty", "leave blank", "your input", "aap batao", "you tell me", "you provide",
                       "html block", "not in sheet", "not provided")) or low in ("n/a", "na", "none", "-", "—", ""):
        return ""
    v = re.sub(r"\s*\((suggested|verify|confirm|assumed|inferred)[^)]*\)\s*$", "", v, flags=re.I)
    m = re.match(r"^([\d.]+)\s*\(.*\)$", v)  # "49.95 (confirm kar lena)" -> 49.95
    return m.group(1) if m else v


def strip_lang_label(text):
    first, _, rest = text.partition("\n")
    return rest if first.strip().lower() in ("html", "text", "plaintext") and rest else text


def parse_result(blocks, header):
    """blocks from EXTRACT_JS -> (main_row, image_rows, images[(orig, new, alt)])."""
    cols, images, pres = {}, [], {}
    arrows, alt_by_num = [], {}
    label = ""
    norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
    by_name = {norm(h): i for i, h in enumerate(header[:61], 1) if h}
    renumbered = []
    for b in blocks:
        if b["t"] == "text":
            label = b["text"].lower()
        elif b["t"] == "pre":
            lines = [ln for ln in b["text"].splitlines() if ln.strip()]
            pairs = [re.match(r"^\s*(\S+\.\w+)\s*(?:->|→|=>)\s*(\S+\.\w+)\s*$", ln) for ln in lines]
            if lines and all(pairs):  # "PS-NH-0004-1.webp -> new-name.webp" lines
                arrows = [m.groups() for m in pairs]
                continue
            for key in ("description", "bullet", "faq", "specification"):
                if key in label:
                    pres[key] = strip_lang_label(b["text"]).strip("\n")
        elif b["t"] == "table":
            head = [c.lower() for c in b["rows"][0]]
            if head[:2] == ["#", "column"]:
                # use the column names only when many rows are numbered off (Claude shifted the table);
                # a single odd name ("Unit price base measure" at #27) must not move a value
                off = sum(1 for r in b["rows"][1:] if len(r) >= 3 and r[0].isdigit()
                          and by_name.get(norm(r[1])) not in (None, int(r[0])))
                use_names = off >= 5
                for r in b["rows"][1:]:
                    # row numbers can be a range ("15-20") when Claude groups blank columns
                    m = re.match(r"^(\d+)(?:\s*[-–]\s*(\d+))?$", r[0]) if len(r) >= 3 else None
                    if use_names and m and not m.group(2) and by_name.get(norm(r[1])):
                        # the column name decides the place: Claude sometimes numbers the rows off by one
                        n = by_name[norm(r[1])]
                        if n != int(m.group(1)):
                            renumbered.append(f"'{r[1]}' #{m.group(1)}->#{n}")
                        cols[n] = r[2]
                    elif m:
                        for n in range(int(m.group(1)), int(m.group(2) or m.group(1)) + 1):
                            cols.setdefault(n, r[2])
            elif "alt text" in head and any("file name" in c and "original" not in c for c in head):
                # "Original file | New file name | Alt text" or just "# | Alt text | File name"
                i_new = next(k for k, c in enumerate(head) if "file name" in c and "original" not in c)
                i_alt = head.index("alt text")
                i_orig = next((k for k, c in enumerate(head) if "original" in c), None)
                images = []
                for r in b["rows"][1:]:
                    if len(r) <= max(i_new, i_alt):
                        continue
                    orig = r[i_orig] if i_orig is not None else ""
                    num = r[0] if r[0].isdigit() else (re.search(r"-(\d+)\.\w+$", orig) or [None, ""])[1]
                    images.append((num, orig, r[i_new], r[i_alt]))
            elif head[:2] == ["#", "alt text"]:
                alt_by_num = {r[0]: r[1] for r in b["rows"][1:] if len(r) >= 2 and r[0].isdigit()}
    if not images and arrows:  # images given as "orig -> new" lines + a separate alt-text table
        for orig, new in arrows:
            num = (re.search(r"-(\d+)\.\w+$", orig) or [None, ""])[1]
            if num not in alt_by_num:
                raise ValueError(f"no alt text for image {orig}")
            images.append((num, orig, new, alt_by_num[num]))
    # Claude may leave out blank columns entirely: only the key ones must be there, the rest stay blank
    if not {C_TITLE, C_HANDLE, C_SKU, C_IMG_POS} <= set(cols) or len(cols) < 35:
        raise ValueError(f"61-column table incomplete: got {len(cols)} columns")
    for key in ("description", "bullet", "faq", "specification"):
        if key not in pres:
            raise ValueError(f"missing code block: {key}")
    if not images:
        raise ValueError("image table not found")
    if renumbered:
        log(f"  {len(renumbered)} columns had the wrong row number in Claude's table - placed by column name "
            f"instead: {', '.join(renumbered[:8])}")

    row = [""] * len(header)
    for n, v in cols.items():
        if n <= 61:
            row[n - 1] = "" if n in BLANK_COLS else clean_value(v)
    row[C_DESC - 1] = pres["description"]
    row[61], row[62], row[63] = pres["specification"], pres["bullet"], pres["faq"]

    handle = row[C_HANDLE - 1]
    image_rows = []
    # the image whose alt text is in column 39 is the main image (position 1); the rest follow
    main_alt = row[C_IMG_ALT - 1].strip().lower()
    rest = list(images)
    main_at = next((k for k, im in enumerate(rest) if im[3].strip().lower() == main_alt), 0)
    if not main_alt:
        row[C_IMG_ALT - 1] = rest[main_at][3]
    main = rest.pop(main_at)
    for i, (_, _, _, alt) in enumerate(rest, start=2):
        r = [""] * len(header)
        r[C_HANDLE - 1], r[C_IMG_POS - 1], r[C_IMG_ALT - 1] = handle, str(i), alt
        image_rows.append(r)
    return row, image_rows, [main] + rest  # images in position order: images[k] belongs to position k + 1


def final_image_name(orig, new):
    """new name goes before the original: <new>-<orig>.<ext>"""
    o, n = Path(orig), Path(new)
    return f"{n.stem}-{o.stem}{o.suffix or n.suffix}"


# ----------------------------------------------------------------- files
DEFAULT_HEADER = [
    'Title', 'URL handle', 'Description', 'Vendor', 'Product category', 'Type', 'Tags',
    'Published on online store', 'Status', 'SKU', 'Variant Barcodes', 'Option1 name', 'Option1 value',
    'Option1 Linked To', 'Option2 name', 'Option2 value', 'Option2 Linked To', 'Option3 name',
    'Option3 value', 'Option3 Linked To', 'Price', 'Compare-at price', 'Cost per item', 'Charge tax',
    'Tax code', 'Unit price total measure', 'Unit price total measure unit', 'Unit price base measure',
    'Unit price base measure unit', 'Inventory tracker', 'Inventory quantity',
    'Continue selling when out of stock', 'Weight value (grams)', 'Weight unit for display',
    'Requires shipping', 'Fulfillment service', 'Product image URL', 'Image position', 'Image alt text',
    'Variant image URL', 'Gift card', 'SEO title', 'SEO description',
    'Color (product.metafields.shopify.color-pattern)', 'Google Shopping / Google product category',
    'Google Shopping / Gender', 'Google Shopping / Age group',
    'Google Shopping / Manufacturer part number (MPN)', 'Google Shopping / Ad group name',
    'Google Shopping / Ads labels', 'Google Shopping / Condition', 'Google Shopping / Custom product',
    'Google Shopping / Custom label 0', 'Google Shopping / Custom label 1',
    'Google Shopping / Custom label 2', 'Google Shopping / Custom label 3',
    'Google Shopping / Custom label 4', 'Packed product length', 'Packed product width',
    'Packed product height', 'Packed product dimension unit',
    'Specifications (product.metafields.custom.specifications)',
    'bullet points (product.metafields.custom.bullet_points)',
    'faqs (product.metafields.custom.faqs)',
]


def read_header():
    """Column header from the template file; if the template is missing, recreate it from the built-in copy."""
    if not TEMPLATE_CSV.exists():
        log(f"{TEMPLATE_CSV.name} not found - creating a new one")
        with open(TEMPLATE_CSV, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerow(DEFAULT_HEADER)
        return list(DEFAULT_HEADER)
    with open(TEMPLATE_CSV, newline="", encoding="utf-8-sig") as f:
        return next(csv.reader(f))


PENDING_CSV = WORK / "products_output_pending.csv"  # used while the main CSV is locked (open in Excel)


def _write_csv(path, rows, header):
    new = not path.exists()
    with open(path, "a", newline="", encoding="utf-8-sig" if new else "utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(header)
        w.writerows(rows)


def copy_to_master(rows, header):
    """Keep the job CSV as it is, and append the same products to the shared master files."""
    if not rows:
        return
    master_store.append_products(
        rows, header, os.environ.get("BOT_JOB", ""), os.environ.get("BOT_SCRAPE_FILE", ""), log)


def flush_pending(header):
    """Move rows saved in the pending file into the main CSV (only possible once the main CSV is not locked)."""
    if not PENDING_CSV.exists():
        return
    try:
        with open(PENDING_CSV, newline="", encoding="utf-8-sig") as f:
            rdr = csv.reader(f)
            next(rdr, None)
            pending = list(rdr)
        if pending:
            _write_csv(OUTPUT_CSV, pending, header)
            copy_to_master(pending, header)
        PENDING_CSV.unlink()
        log(f"  {len(pending)} pending rows moved into {OUTPUT_CSV.name}")
    except PermissionError:
        pass  # main CSV still locked: keep the rows in the pending file for later


_HANDLE_LOCK = threading.Lock()


def _handles_taken(skip_sku):
    """URL handle -> SKU for every product already saved (job CSV + master), other than skip_sku."""
    taken = {}
    paths = [OUTPUT_CSV, PENDING_CSV]
    try:
        paths.append(master_store._products_path())
    except Exception:
        pass
    for path in paths:
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                for r in csv.reader(f):
                    if len(r) >= C_SKU and r[0].strip() and r[C_SKU - 1].strip() and r[C_SKU - 1].strip() != skip_sku:
                        taken.setdefault(r[C_HANDLE - 1].strip(), r[C_SKU - 1].strip())
        except (OSError, csv.Error):
            continue
    return taken


def unique_handle(rows):
    """Two products with one URL handle become ONE product in Shopify (the second overwrites the first).
    If the handle already belongs to another SKU, add the colour/variant words of the title, else -2, -3 ..."""
    main = rows[0]
    sku, handle = main[C_SKU - 1].strip(), main[C_HANDLE - 1].strip()
    taken = _handles_taken(sku)
    if not handle or handle not in taken:
        return
    words = [w for w in re.sub(r"[^a-z0-9]+", " ", main[C_TITLE - 1].lower()).split() if w not in handle.split("-")]
    tail = re.sub(r"^COW-\d+-|-New$", "", sku).lower()
    base = handle.split("-")
    fit = lambda extra: "-".join(base[:max(1, 6 - len(extra.split("-")))] + [extra])  # the handle keeps 6 words at most
    options = [fit(w) for w in words[-2:][::-1]] + [fit(tail)] + [fit(str(n)) for n in range(2, 50)]
    new = next(h for h in (re.sub(r"[^a-z0-9-]+", "-", o).strip("-") for o in options) if h not in taken and h != handle)
    for r in rows:
        if r[C_HANDLE - 1].strip() == handle:
            r[C_HANDLE - 1] = new
    log(f"  URL handle '{handle}' is already used by {taken[handle]} - changed to '{new}' so Shopify keeps both products")


def append_rows(rows, header):
    """Write to the main CSV; if it is locked, keep going by saving to the pending file (never stop the bot)."""
    flush_pending(header)
    try:
        _write_csv(OUTPUT_CSV, rows, header)
    except PermissionError:
        _write_csv(PENDING_CSV, rows, header)
        log(f"  {OUTPUT_CSV.name} is locked (open in Excel?) - saved to {PENDING_CSV.name} instead, bot continues. "
            f"Close the CSV and the rows will be moved automatically.")
        return
    copy_to_master(rows, header)


UPLOAD_THREADS = int(CFG.get("upload_threads") or 1)  # images of one product uploaded at the same time


TYPES_CSV = Path(os.environ.get("BOT_TYPES_FILE") or HERE.parent.parent / "collections" / "product_types.csv")
_types_waiting = []  # (type, sku, job, when) not written yet because a sheet was open in Excel


def record_types(items, quiet=False):
    """Map every (type, sku) in product_type_map.csv and keep the product count of each type in product_types.csv."""
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    _types_waiting.extend((t, sku, os.environ.get("BOT_JOB", ""), now) for t, sku in items if t and t.strip())
    if not _types_waiting:
        return
    try:
        new, counted, moved = type_map.record(TYPES_CSV, _types_waiting)
    except PermissionError:
        log(f"  {TYPES_CSV.name} or product_type_map.csv is locked (open in Excel?) - {len(_types_waiting)} "
            f"product(s) kept and added after the next product or on the next run")
        return
    _types_waiting.clear()
    if new:
        log(f"  new product type(s) added to {TYPES_CSV.name}: {', '.join(map(repr, new))}")
    for sku, old, one in moved:
        log(f"  {sku} moved from type {old!r} to {one!r}")
    for one in dict.fromkeys(counted):
        log(f"  product type {one!r}: {type_map.count_of(TYPES_CSV, one)} product(s) in {TYPES_CSV.name}")
    if not (new or counted or moved) and not quiet:
        log(f"  product already counted under its type in {TYPES_CSV.name}")


def sync_types_from_output():
    """Types of products already in this job's output (e.g. saved while the sheet was locked)."""
    items = []
    for path in (OUTPUT_CSV, PENDING_CSV):
        if path.exists():
            with open(path, newline="", encoding="utf-8-sig") as f:
                rdr = csv.reader(f)
                next(rdr, None)
                items += [(r[C_TYPE - 1], r[C_SKU - 1]) for r in rdr if len(r) >= C_SKU and r[0]]
    record_types(items, quiet=True)


def skipped_skus():
    """Products left behind after SEO was resumed 3 times and still did not move on."""
    path = WORK / "skipped.txt"
    if not path.exists():
        return []
    return [line.strip() for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]


def is_set(sku):
    """Two-piece listings: two item codes joined by '+' (a trailing '+' alone is a single product)."""
    core = re.sub(r"^COW-\d+-", "", sku)
    core = re.sub(r"-New$", "", core)
    return len([p for p in core.split("+") if p.strip()]) >= 2


def unclear_set(sku):
    if not is_set(sku):
        return False
    kg, spec, title = SHEET_WEIGHT.get(sku, (None, "", ""))
    return not kg and weights.net_weight(spec, sku, title) is None


def skip_product(sku, state, why):
    path = WORK / "skipped.txt"
    if sku not in skipped_skus():
        with open(path, "a", encoding="utf-8") as f:
            f.write(sku + "\n")
    if sku not in state["done"]:
        state["done"].append(sku)
    log(f"  SKIPPED {sku} ({why}) - written to {path.name}")


def load_state():
    """Which SKUs are already finished = the SKUs found in the output CSV. No output file -> start from zero."""
    done = []
    for path in (OUTPUT_CSV, PENDING_CSV):  # the pending file holds rows written while the main CSV was locked
        if path.exists():
            with open(path, newline="", encoding="utf-8-sig") as f:
                rdr = csv.reader(f)
                next(rdr, None)
                done += [r[C_SKU - 1] for r in rdr if len(r) >= C_SKU and r[0] and r[C_SKU - 1]]
    known = set(done)
    for sku in skipped_skus():
        if sku not in known:
            done.append(sku)
            known.add(sku)
    return {"done": done}


def batch_products(path):
    ws = openpyxl.load_workbook(path, read_only=True)["Products"]
    rows = list(ws.iter_rows(values_only=True))
    head = list(rows[0])
    ix_sku, ix_dir, ix_price = head.index("SKU"), head.index("Images Folder"), head.index("Price")
    ix_status = head.index("Status") if "Status" in head else None
    ix_sale = head.index("Sale Price") if "Sale Price" in head else None
    ix_rrp = head.index("RRP") if "RRP" in head else None
    ix_kg = head.index("Weight") if "Weight" in head else None
    ix_spec = head.index("Description Specification") if "Description Specification" in head else None
    ix_title = head.index("Title") if "Title" in head else None
    out = {}
    for r in rows[1:]:
        if ix_status is not None and str(r[ix_status] or "").strip().upper() != "OK":
            continue  # variation / ended listings: Claude skips them, so the bot must not count them
        if r[ix_sku]:
            sku = re.sub(r"\(.*?\)", "", str(r[ix_sku])).strip()
            out[sku] = r[ix_dir]
            SHEET_PRICE[sku] = re.sub(r"[^\d.]", "", str(r[ix_price] or ""))  # "AU $49.95" -> "49.95"
            if ix_sale is not None:
                SHEET_SALE[sku] = re.sub(r"[^\d.]", "", str(r[ix_sale] or ""))
            if ix_rrp is not None:
                SHEET_RRP[sku] = re.sub(r"[^\d.]", "", str(r[ix_rrp] or ""))
            SHEET_WEIGHT[sku] = (weights.sheet_kg(r[ix_kg]) if ix_kg is not None else None,
                                 str(r[ix_spec] or "") if ix_spec is not None else "",
                                 str(r[ix_title] or "") if ix_title is not None else "")
    return out  # SKU -> images folder from the sheet


MAX_IMAGES = int(CFG.get("max_images", 20))
CHAT_IMAGE_LIMIT = 100


class ChatFull(Exception):
    """The chat cannot take the next product's images: continue the batch in a new chat."""


def find_images(sku, sheet_folder):
    checked = []
    for cand in (sheet_folder, Path(CFG["images_root"]) / sku):
        if not cand:
            continue
        if not Path(cand).is_dir():
            checked.append(f"{cand} (folder does not exist)")
            continue
        files = [p for p in Path(cand).iterdir() if p.suffix.lower() in (".webp", ".png", ".jpg", ".jpeg")]
        if files:
            key = lambda p: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.stem)]
            return sorted(files, key=key)[:MAX_IMAGES]  # Claude accepts at most 20 files in one message
        checked.append(f"{cand} (folder has no images)")
    raise ImagesNotFound(f"checked: {'; '.join(checked) or 'no folder path known'}")


# ----------------------------------------------------------------- browser
SCROLL_JS = """
() => {
  const box = document.querySelector('[data-autoscroll-container=true]');
  if (box) box.scrollTo(0, box.scrollHeight);
}
"""


def read_response(page):
    if isinstance(page, DesktopChat):
        return page.read()
    page.evaluate(SCROLL_JS)  # scroll to the very end so the whole reply is rendered
    time.sleep(0.5)
    return page.evaluate(EXTRACT_JS)


BANNERS_JS = """() => [...document.querySelectorAll('[role="alert"], [role="status"]')]
  .map((e) => e.innerText.replace(/\\s+/g, ' ').trim()).filter(Boolean)"""


def banners(page):
    if isinstance(page, DesktopChat):
        return []
    try:
        return page.evaluate(BANNERS_JS)
    except Exception:
        return []


def limit_wait_seconds(text):
    """Seconds until the reset time in a Claude limit message (+2 min), or 30 min if no time is given."""
    m = re.search(r"(?:resets?|until|available again|try again)\s*(?:at|after|by)?\s*"
                  r"(\d{1,2})(?::(\d{2}))?\s*(AM|PM)?", text, re.I)
    if not m:
        return 30 * 60
    hh, mm, ap = int(m.group(1)), int(m.group(2) or 0), (m.group(3) or "").upper()
    if ap == "PM" and hh < 12:
        hh += 12
    if ap == "AM" and hh == 12:
        hh = 0
    now = datetime.datetime.now()
    target = now.replace(hour=hh % 24, minute=mm, second=0, microsecond=0)
    if target <= now:
        if now - target < datetime.timedelta(hours=6):
            return 60  # the reset time has already passed: the limit is over
        target += datetime.timedelta(days=1)
    return int((target - now).total_seconds()) + 120


def sleep_for_limit(text):
    wait_s = limit_wait_seconds(text)
    log(f"  Claude usage limit reached ({text[:120]}) - waiting {wait_s // 60} min for the reset")
    print("@@STATUS " + json.dumps({
        "state": "limit", "until": time.time() + wait_s,
        "message": "Claude usage limit reached. The bot waits for the reset and then continues by itself."}),
        flush=True)
    time.sleep(wait_s)
    print("@@STATUS " + json.dumps({"state": "running"}), flush=True)
    log("  limit reset time reached - continuing")


def wait_done(page, seen=0, timeout=900):
    """Wait for a NEW reply (more than `seen` replies in the chat) to finish and stop changing."""
    start = time.time()
    end, last, stable, next_note = start + timeout, None, 0, start + 60
    next_net = next_banner = start + 10
    save_nudge = False
    old_banners = set(banners(page))  # a limit banner that was already there before this message is stale
    log("  waiting for Claude's reply...")
    time.sleep(3)
    while time.time() < end:
        if time.time() >= next_net:
            next_net = time.time() + 30
            if not internet_ok():
                raise NetworkLost("the internet connection was lost while waiting for Claude")
        if time.time() >= next_banner:
            next_banner = time.time() + 10
            hit = next((t for t in banners(page) if LIMIT_RE.search(t) and t not in old_banners), None)
            if hit:  # Claude shows the limit as a banner and does not send the message
                old_banners.add(hit)
                sleep_for_limit(hit)
                box = page.locator('div[contenteditable="true"]').last
                if box.inner_text().strip():
                    box.click()
                    page.keyboard.press("Enter")
                    log("  the message was still waiting in the message box - sent it again")
                start = time.time()
                end, next_note = start + timeout, start + 60
                continue
        r = read_response(page)
        if r and r["count"] <= seen:
            time.sleep(2)
        else:
            busy = bool(r and r["streaming"])
            cur = r["text"] if r else None
            stable = stable + 1 if (cur == last and not busy and cur) else 0
            last = cur
            if stable >= 3 and CONN_LOST_RE.search(cur):
                raise NetworkLost("Claude lost the connection while replying (the reply is incomplete)")
            if stable >= 3:
                log(f"  Claude finished replying after {int(time.time() - start)}s ({len(cur)} chars)")
                return r
            time.sleep(2)
        if time.time() >= next_note:
            elapsed = int(time.time() - start)
            log(f"  still waiting for Claude ({elapsed}s so far)")
            next_note += 60
            # Desktop: Claude often finishes in chat but forgets to overwrite claude_reply.md
            if isinstance(page, DesktopChat) and not save_nudge and elapsed >= 90:
                save_nudge = True
                log("  Claude's chat may be done but claude_reply.md did not change - asking Claude to save it")
                send(page, "If you already answered, save your whole previous answer, exactly as you wrote it in "
                     f"markdown, to this file (overwrite it): {REPLY_FILE}. Do not rewrite the product. Only save the file.")
    raise TimeoutError("Claude did not finish in time")


def composer(page):
    return page.locator('div[contenteditable="true"]').last


def page_text(page):
    try:
        return page.locator("body").inner_text(timeout=3000)
    except Exception:
        return ""


def upload_blocked(page):
    low = page_text(page).lower()
    return "upload failed" in low or "limit for file uploads" in low


def clear_composer(page):
    """Wipe the unsent draft so the same command is not written on top of itself."""
    box = composer(page)
    box.click()
    page.keyboard.press("Control+a")
    page.keyboard.press("Backspace")
    time.sleep(0.3)


def remove_attached_files(page):
    """Take every file chip off the unsent message, including failed uploads."""
    for _ in range(12):
        button = page.locator(
            'button[aria-label*="Remove" i], button[aria-label*="Dismiss" i], button[aria-label*="Delete file" i]'
        )
        if not button.count():
            break
        button.first.click()
        time.sleep(0.2)
    clear_composer(page)


def chat_file_input(page):
    """The chat file button. Skip the folder picker, which rejects a single xlsx."""
    chosen = page.locator('input[type="file"]:not([webkitdirectory])')
    if chosen.count():
        return chosen.first
    return page.locator('input[type="file"]').first


def wait_out_upload_limit(page):
    remove_attached_files(page)
    log("  Claude file upload limit is showing. Not attaching another file and not typing the command again.")
    sleep_for_limit("You've reached your limit for file uploads. Try again later.")


def send(page, text, files=None, click=True):
    """Never attach a file. The path of each file is written in the message instead."""
    if files:
        lines = [str(Path(f).resolve()) for f in files]
        text = text.rstrip() + "\nDo not upload. Read these paths from the allowed folder:\n" + "\n".join(lines)
        log("  not uploading. Path given: " + " ; ".join(lines))
    if isinstance(page, DesktopChat):
        text = (text.rstrip() + f"\n\nWhen you finish, save your whole answer, exactly as you wrote it here in "
                f"markdown, to this file (overwrite it): {REPLY_FILE}. Do this for every answer, also questions.")
        page.send(text, click=click)
        log(f"  message sent in Claude Desktop: {text[:90]!r}")
        return
    box = composer(page)
    try:
        existing = " ".join(box.inner_text().split())
    except Exception:
        existing = ""
    if existing and " ".join(text.split())[:80] in existing:
        log("  the same command is already in the box, not typing it again")
        return
    if existing:
        clear_composer(page)
        box = composer(page)
    box.click()
    page.keyboard.insert_text(text)
    time.sleep(1)
    page.keyboard.press("Enter")
    log(f"  message sent: {text[:90]!r}")


MODEL_BTN = '[data-testid="model-selector-dropdown"]'


def select_model(page):
    """Pick the Claude model and effort from config.json in the chat that is open (stops if it cannot)."""
    model, effort = CFG.get("claude_model", ""), CFG.get("claude_effort", "")
    if not model and not effort:
        return
    if isinstance(page, DesktopChat):
        log(f"  Claude Desktop model: use {model} {effort} in the open chat".strip())
        return
    if not page.locator(MODEL_BTN).count():
        shown = page_text(page)
        model_ok = not model or model.lower() in shown.lower()
        effort_ok = not effort or re.search(rf"(?<!\w){re.escape(effort)}(?!\w)", shown)
        if model_ok and effort_ok:
            log(f"  Claude Desktop model already set: {model} {effort}".strip())
            return
    want = " ".join(x for x in (model, effort) if x)
    has = lambda label, word: not word or re.search(rf"(?<!\w){re.escape(word)}(?!\w)", label, re.I)
    btn = page.locator(MODEL_BTN).first
    label = lambda: btn.get_attribute("aria-label") or btn.inner_text()
    menu_item = lambda role, word: page.locator(f'[role="menu"] [role="{role}"]').filter(
        has_text=re.compile(rf"^\s*{re.escape(word)}", re.I))  # item text runs into its description
    for attempt in range(2):
        try:
            btn.wait_for(timeout=20000)
            if has(label(), model) and has(label(), effort):
                log(f"  Claude model: {label().replace('Model:', '').strip()}")
                return
            log(f"  selecting Claude model {want} (now: {label().replace('Model:', '').strip()})")
            if not has(label(), model):
                btn.click()
                time.sleep(1)
                menu_item("menuitemradio", model).first.click(timeout=10000)
                time.sleep(1.5)
            if not has(label(), effort):
                if not page.locator('[role="menu"]').count():
                    btn.click()
                    time.sleep(1)
                menu_item("menuitem", "Effort").first.click(timeout=10000)
                time.sleep(1)
                menu_item("menuitemradio", effort).last.click(timeout=10000)
                time.sleep(1.5)
        except Exception as e:
            if browser_closed(e):
                raise
            log(f"  could not use the model menu ({type(e).__name__}: {str(e)[:120]})")
        finally:
            for _ in range(3):
                if not page.locator('[role="menu"]').count():
                    break
                page.keyboard.press("Escape")
                time.sleep(0.5)
    try:
        now = label()
    except Exception:
        now = "unknown"
    if has(now, model) and has(now, effort):
        log(f"  Claude model: {now.replace('Model:', '').strip()}")
        return
    raise SystemExit(f"Could not select the Claude model {want} (the chat shows {now.replace('Model:', '').strip()!r}). "
                     f"The bot stopped so it does not use another model. Click Resume to try again.")


def batch_groups(batches, state):
    """Finished batches stay on disk. Only a batch with products left is sent to Claude."""
    done = set(state["done"])
    finished, remaining = [], []
    for batch in batches:
        skus = list(batch_products(batch))
        if skus and all(sku in done for sku in skus):
            finished.append(batch)
        else:
            remaining.append(batch)
    return finished, remaining


def write_batch_log(batches, state):
    """Backend record: which batches are finished, which are left, and which one is in progress."""
    finished, remaining = batch_groups(batches, state)
    current = remaining[0].name if remaining else "none"
    done_names = ", ".join(b.name for b in finished) or "none"
    left_names = ", ".join(b.name for b in remaining) or "none"
    line = (f"{time.strftime('%Y-%m-%d %H:%M:%S')}  "
            f"done {len(finished)} ({done_names}) | "
            f"remaining {len(remaining)} ({left_names}) | "
            f"current {current}")
    path = WORK / "batches_status.txt"
    with path.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")
    log(f"Batch log: {len(finished)} done, {len(remaining)} remaining. Only {current} is sent.")
    return finished, remaining


def verify_batch(batch):
    """Check the output file itself: every product of the batch must be saved, and only once."""
    saved = load_state()["done"]
    skus = list(batch_products(batch))
    missing = [s for s in skus if s not in saved]
    if missing:
        raise SystemExit(f"Check failed for {batch.name}: {len(missing)} of {len(skus)} products are not in "
                         f"{OUTPUT_CSV.name} ({', '.join(missing)}). Click Resume to make them.")
    twice = [s for s in skus if saved.count(s) > 1]
    log(f"  check: {batch.name} is complete - all {len(skus)} products are in {OUTPUT_CSV.name}"
        + (f". WARNING: saved more than once: {', '.join(twice)}" if twice else ", no duplicates"))


def dump(name, data):
    DEBUG_DIR.mkdir(exist_ok=True)
    (DEBUG_DIR / f"{name}.json").write_text(json.dumps(data, indent=1, ensure_ascii=False), encoding="utf-8")


def save_result(r, header, products, state, asked_sku=None):
    """Parse one Claude result, copy renamed images, append CSV rows. Returns (sku, rows written)."""
    log("  result received - reading the columns, description, bullets, FAQ and image table")
    try:
        row, image_rows, images = parse_result(r["blocks"], header)
    except Exception as e:
        dump(f"fail_{int(time.time())}", r)
        raise SystemExit(f"Parse failed ({e}); response saved in debug\\ - stopping.")
    if row[C_SKU - 1] not in products and asked_sku:  # Claude wrote a placeholder: use the SKU we sent images for
        log(f"  SKU in result is {row[C_SKU - 1]!r}, using {asked_sku} (the SKU the images were sent for)")
        row[C_SKU - 1] = asked_sku
    sku = row[C_SKU - 1] or "unknown"
    if not row[C_VENDOR - 1]:
        row[C_VENDOR - 1] = VENDOR
        log(f"  vendor was empty - set to {VENDOR}")
    if not row[C_TAX - 1]:
        row[C_TAX - 1] = "TRUE"
        log("  charge tax was empty - set to TRUE")
    if "Option1 name" in header and not row[header.index("Option1 name")] and not row[header.index("Option1 value")]:
        row[header.index("Option1 name")], row[header.index("Option1 value")] = "Title", "Default Title"
        log("  option 1 was empty - set to Title / Default Title (single variant)")
    fix_categories(row, header)
    one = product_type.singular(row[C_TYPE - 1])
    if one != row[C_TYPE - 1]:
        log(f"  type '{row[C_TYPE - 1]}' changed to the singular '{one}'")
        row[C_TYPE - 1] = one
    if COLOR_COL in header:
        i = header.index(COLOR_COL)
        was = row[i].strip()
        cat = row[header.index("Product category")] if "Product category" in header else ""
        if not color.allowed_for(cat):
            shade = ""
        else:
            shade = (color.pick(was) or color.from_text(row[C_TITLE - 1]) or color.from_text(was)
                     or color.from_text(row[C_DESC - 1]) or "Multicolor")
        if not shade and was:
            log(f"  color '{was}' left empty: the Shopify category '{cat}' has no Color field")
            row[i] = shade
        elif shade != was:
            log(f"  color '{was}' changed to the official Shopify color '{shade}'")
            row[i] = shade
    fix_packed(row, header)
    if "Status" in header and row[header.index("Status")] != "draft":
        log(f"  status {row[header.index('Status')]!r} set to 'draft'")
        row[header.index("Status")] = "draft"
    if "Google Shopping / Condition" in header:
        i = header.index("Google Shopping / Condition")
        row[i] = row[i].strip().lower()
    if sku in SHEET_WEIGHT and "Weight value (grams)" in header:
        kg, spec, title = SHEET_WEIGHT[sku]
        net = weights.net_weight(spec, sku, title)
        grams = net if net else (round(kg * 1000) if kg else None)
        if grams:
            row[header.index("Weight value (grams)")] = str(grams)
            if "Weight unit for display" in header:
                row[header.index("Weight unit for display")] = "kg"
        net_note = weights.net_text(spec, sku, title)
        if kg or net_note:
            row[C_DESC - 1] = weights.with_shipping(row[C_DESC - 1], kg, net_note)
        log(f"  weight: {grams or '(empty)'} g from the "
            + (f"net weight in the sheet specs ({net_note}, also in the description)" if net
               else "sheet Weight - no clear net weight in the specs")
            + (f"; shipping weight {weights.kg_text(kg)} kg added to the description" if kg else ""))
    log(f"  result read OK for {sku}: '{row[0]}' | {len(images)} images")
    if sku in state["done"]:  # Claude repeated a finished product: writing it again would duplicate it in Shopify
        log(f"  {sku} is already in {OUTPUT_CSV.name} - this duplicate result is ignored")
        return sku, 0
    sale = SHEET_SALE.get(sku, "")
    if sale:  # Costway sheet already has the selling price and compare-at price
        row[C_COST - 1] = SHEET_PRICE.get(sku, "") or row[C_COST - 1]
        try:
            row[C_PRICE - 1] = f"{float(sale):.2f}"
            if SHEET_RRP.get(sku):
                row[C_COMPARE - 1] = f"{float(SHEET_RRP[sku]):.2f}"
        except ValueError:
            row[C_PRICE - 1] = sale
        log(f"  costway prices kept from the sheet: cost {row[C_COST - 1] or '(empty)'}, "
            f"price {row[C_PRICE - 1]}, compare-at {row[C_COMPARE - 1] or '(empty)'}")
    else:
        if not row[C_COST - 1]:  # Claude leaves cost for us: use the supplier price from the sheet
            row[C_COST - 1] = SHEET_PRICE.get(sku, "")
            log(f"  cost per item taken from the sheet: {row[C_COST - 1] or '(empty)'}")
        try:  # selling price (column 21) = Post Price from the calculator, using Cost per item as the vendor price
            row[C_PRICE - 1] = f"{post_price(row[C_COST - 1]):.2f}"
            log(f"  price: vendor {row[C_COST - 1]} -> Post Price {row[C_PRICE - 1]}")
        except (ValueError, TypeError):
            log(f"  WARNING: could not calculate price from cost {row[C_COST - 1]!r} - Price left blank")
    src = find_images(sku, products.get(sku))
    out = RENAMED_DIR / sku
    out.mkdir(parents=True, exist_ok=True)
    old = [p for p in out.iterdir() if p.is_file()]
    if old:  # copies left by an earlier attempt that was stopped before the rows were saved
        for p in old:
            p.unlink()
        log(f"  removed {len(old)} images left in {out.name} by an earlier unfinished attempt")
    log(f"  renaming {len(images)} images into {out}")
    renamed = []
    for num, orig, new, _ in images:
        f = next((p for p in src if p.name == orig or (num and p.stem.endswith(f"-{num}"))), None)
        if f is None:
            raise SystemExit(f"{sku}: no source image for #{num or orig}")
        dest = out / final_image_name(f.name, new)
        shutil.copy(f, dest)
        renamed.append(dest)
    log(f"  images renamed: {len(images)} files")
    if image_api.enabled():
        threads = max(1, min(UPLOAD_THREADS, len(renamed)))
        log(f"  uploading {len(renamed)} images to Bunny" + (f" ({threads} at a time)" if threads > 1 else ""))
        started = time.time()
        try:
            if threads > 1:
                from concurrent.futures import ThreadPoolExecutor
                with ThreadPoolExecutor(threads) as pool:
                    urls = list(pool.map(image_api.upload, renamed))
            else:
                urls = [image_api.upload(dest) for dest in renamed]
        except SystemExit as e:
            msg = str(e.code if e.code not in (None, 0) else e)
            if "Bunny" not in msg:
                raise
            raise RuntimeError(msg) from e
        for pos, (url, r) in enumerate(zip(urls, [row] + image_rows), start=1):
            r[C_IMG_URL - 1] = url
            log(f"  image {pos}/{len(renamed)} -> {url}")
        log(f"  upload took {round(time.time() - started)}s")
    with _HANDLE_LOCK:  # several upload threads save at once: check and write the handle together
        unique_handle([row] + image_rows)
        append_rows([row] + image_rows, header)
    log(f"  {1 + len(image_rows)} rows added to {OUTPUT_CSV.name}")
    record_types([(row[C_TYPE - 1], sku)])
    state["done"].append(sku)
    return sku, 1 + len(image_rows)


IMAGE_ASK_RE = re.compile(
    r"\b(send|share|upload|provide|attach)\b[^\n]{0,80}\b(images?|photos?|pictures?|pics)\b"
    r"|\b(images?|photos?|pictures?|pics|tasveer\w*|tasaweer)\b[^\n]{0,40}"
    r"\b(bhej\w*|de\s*do|dein|dijiye|chahiye|upload|share|send|attach)\b"
    r"|\b(need|waiting for|require|please share|please send)\b[^\n]{0,40}\b(images?|photos?|pictures?)\b", re.I)
UNSEEN_IMAGES_RE = re.compile(
    r"could not (view|see|open|read) (the )?(product )?(photos|images|image folder)"
    r"|outside the job folder"
    r"|not checked against the (photos|images)"
    r"|could not (view|open|read) the image folder"
    r"|image folder is outside", re.I)
NOTHING_LEFT_RE = re.compile(
    r"no (more )?products left|no (more )?(skus|listings|products|items) (left|remaining)"
    r"|nothing (else |more )?(is )?(left|remaining)"
    r"|all (the )?(\d+ )?(products|skus|items|listings)\b[^.\n]{0,40}\b(are|have been) "
    r"(done|completed?|finished|listed|processed|covered|optimi[sz]ed)"
    r"|\b(batch|file|sheet)\s*\d*\s*(is|has been|are) (now )?(finished|complete|completed|done)"
    r"|(upload|send|share|provide) the next (batch|file)", re.I)
MAX_NUDGES = 3  # replies in a row that do not move the batch forward before the bot stops


OTHER_TEMPLATE = {"handle", "bodyhtml", "variantsku", "imagesrc", "variantprice", "variantgrams",
                  "variantinventorypolicy"}  # columns of the standard Shopify export, not of this project's sheet


def other_template(r):
    """True when Claude's '# | Column | Value' table uses a different Shopify template than the project sheet."""
    for b in r["blocks"]:
        if b["t"] == "table" and b.get("rows") and [c.lower() for c in b["rows"][0][:2]] == ["#", "column"]:
            names = {re.sub(r"[^a-z0-9]", "", row[1].lower()) for row in b["rows"][1:] if len(row) > 1}
            return len(names & OTHER_TEMPLATE) >= 2
    return False


_LIMIT_RE = re.compile(
    r"usage limit|message limit|(hour|daily|weekly) limit|limit (reached|hit)|reached (your|the) limit"
    r"|hit (your|the) limit|out of (free )?messages|out of usage|limit (will )?resets?", re.I)
LIMIT_WARNING_RE = re.compile(r"\d+\s*%\s*of (your|the)\b[^.]{0,40}\blimit", re.I)  # "Over 90% of your 5-hour limit used"


class _LimitMatcher:
    """A real limit message; the 'Over 90% of your limit used' warning is not one (Claude still answers)."""
    def search(self, text):
        return None if LIMIT_WARNING_RE.search(text) else _LIMIT_RE.search(text)


LIMIT_RE = _LimitMatcher()
TEMPLATE_ASK_RE = re.compile(
    r"template[^\n]{0,120}?\b(isn.?t in|is not in|not in my|missing|don.?t have|can.?t find|not available)"
    r"|\b(upload|send|share|provide|attach)\s+(me\s+)?(the\s+)?(product[_ ])?template"
    r"|need[^\n]{0,60}\bcolumn headers", re.I)
CONN_LOST_RE = re.compile(r"connection lost\.?\s*claude may still be working|claude may still be working on this", re.I)

REQUIRED_COLS = CFG.get("required_columns", [5, 49, 50])  # a result with any of these empty is asked for again


def parse_problem(r, header):
    """Why a result cannot be read (incomplete 61-column table, no image table ...), or None."""
    try:
        parse_result(r["blocks"], header)
    except Exception as e:
        return str(e)
    return None


def missing_required(r, header):
    """'5 Product category', ... for required columns Claude left empty or as 'Aap batao'."""
    try:
        row, _, _ = parse_result(r["blocks"], header)
    except Exception:
        return []  # save_result reports the parse problem itself
    return [f"{n} {header[n - 1]}" for n in REQUIRED_COLS if not row[n - 1].strip()]


CATEGORY_COLS = (("Product category", shopify_category.SHOPIFY, "the Shopify product taxonomy"),
                 ("Google Shopping / Google product category", shopify_category.GOOGLE, "the Google product taxonomy"))


def fix_categories(row, header):
    """Snap both category columns to the official lists. Returns the columns that still have no listed category."""
    bad = []
    for col, names, source in CATEGORY_COLS:
        if col not in header or not names:
            continue
        i = header.index(col)
        value = row[i].strip()
        if not value or value in names:
            continue
        hit = shopify_category.nearest(value, names)
        if hit:
            log(f"  {col}: '{value}' is not in {source} - using '{hit}'")
            row[i] = hit
        else:
            bad.append(f"{col} '{value}' is not a category of {source}")
    return bad


COLOR_COL = "Color (product.metafields.shopify.color-pattern)"
PACKED_COLS = ("Packed product length", "Packed product width", "Packed product height")
PACKED_UNIT = "Packed product dimension unit"


def fix_packed(row, header):
    """Shopify rejects the whole file unless all packed dimensions are positive numbers with a unit, or all blank."""
    if not all(c in header for c in PACKED_COLS + (PACKED_UNIT,)):
        return
    idx = [header.index(c) for c in PACKED_COLS]
    unit = header.index(PACKED_UNIT)
    try:
        ok = all(0 < float(row[i].strip()) < 2_000_000_000 for i in idx)
    except ValueError:
        ok = False
    if ok:
        row[unit] = row[unit].strip() or "cm"
        return
    if any(row[i].strip() for i in idx + [unit]):
        log(f"  packed dimensions {[row[i] for i in idx]} {row[unit]!r} are not complete - left empty")
    for i in idx + [unit]:
        row[i] = ""


def unclear_color(r, header):
    """Claude's Color value when it is not one official Shopify color (Multicolor, Natural ...), else None."""
    if COLOR_COL not in header:
        return None
    try:
        row, _, _ = parse_result(r["blocks"], header)
    except Exception:
        return None
    if "Product category" in header and not color.allowed_for(row[header.index("Product category")]):
        return None
    value = row[header.index(COLOR_COL)].strip()
    return None if color.pick(value) else value


BRAND_RE = re.compile(r"\b(costway|gymax|goplus|honey ?joy|babyjoy|tangkula|topbuy)\b", re.I)


def brand_on_images(r, header):
    """Brand name Claude read off the photos (in an image's new file name or alt text), else None."""
    try:
        _, _, images = parse_result(r["blocks"], header)
    except Exception:
        return None
    for _, _, new, alt in images:
        m = BRAND_RE.search(f"{new} {alt}")
        if m:
            return m.group(0)
    return None


def brand_in_text(r, header):
    """Brand name in the title, SEO text, tags, description, bullets or FAQ, else None."""
    try:
        row, _, _ = parse_result(r["blocks"], header)
    except Exception:
        return None
    fields = [row[i] for i in range(min(len(row), 61)) if i + 1 not in (C_SKU, C_VENDOR, C_IMG_URL)]
    fields += row[62:64]  # bullets and FAQ; the specifications are the supplier's own text
    m = BRAND_RE.search(" ".join(fields))
    return m.group(0) if m else None


def bad_categories(r, header):
    try:
        row, _, _ = parse_result(r["blocks"], header)
    except Exception:
        return []
    return fix_categories(row, header)


def broad_category(r, header):
    """(category, its sub-categories) when the Shopify category stops at a level that still has sub-categories
    and is at most 3 levels deep, else None."""
    if "Product category" not in header:
        return None
    try:
        row, _, _ = parse_result(r["blocks"], header)
    except Exception:
        return None
    fix_categories(row, header)
    cat = row[header.index("Product category")].strip()
    subs = shopify_category.children(cat)
    return (cat, subs) if subs and cat.count(" > ") < 3 else None


def short_images(r, header, products, asked_sku=None):
    """(SKU, images in Claude's table, images in the folder) when Claude named fewer images than the folder has."""
    try:
        row, _, images = parse_result(r["blocks"], header)
        sku = row[C_SKU - 1] if row[C_SKU - 1] in products else asked_sku
        have = len(find_images(sku, products.get(sku))) if sku else 0
    except Exception:
        return None
    return (sku, len(images), have) if len(images) < have else None


def is_result(r):
    """A finished product: the reply contains the '# | Column | Value' table."""
    return any(b["t"] == "table" and [c.lower() for c in b["rows"][0][:2]] == ["#", "column"]
               for b in r["blocks"] if b.get("rows"))


def mentioned_skus(text, skus):
    """SKUs of this batch that appear in the text, in the order they appear."""
    hits = []
    for s in skus:
        m = re.search(rf"(?<![A-Za-z0-9-]){re.escape(s)}(?![A-Za-z0-9-])", text, re.I)
        if m:
            hits.append((m.start(), s))
    return [s for _, s in sorted(hits)]


CHAT_URL_FILE = WORK / "claude_chat.txt"


def saved_chat():
    """The one Claude chat where the job folder was already allowed."""
    if not CHAT_URL_FILE.is_file():
        return ""
    url = CHAT_URL_FILE.read_text(encoding="utf-8").strip()
    return url if "/chat/" in url else ""


def remember_chat(page):
    url = page.url or ""
    if "/chat/" not in url:
        return ""
    CHAT_URL_FILE.write_text(url, encoding="utf-8")
    log(f"  this chat will be reused so folder access is not asked again: {url}")
    return url


def remember_open_chat(browser):
    """If that chat is already open in Chrome, keep using it."""
    for context in browser.contexts:
        for open_page in context.pages:
            url = open_page.url or ""
            if "claude.ai/chat/" in url:
                CHAT_URL_FILE.write_text(url, encoding="utf-8")
                log(f"  found the open chat and will keep using it: {url}")
                return url
    return saved_chat()


def remaining_batch_file(batch, todo):
    """A sheet of only the products still left, so Claude does not see the finished ones."""
    wb = openpyxl.load_workbook(batch)
    ws = wb["Products"]
    header = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    sku_col = header.index("SKU") + 1
    for row in range(ws.max_row, 1, -1):
        sku = re.sub(r"\(.*?\)", "", str(ws.cell(row, sku_col).value or "")).strip()
        if sku not in todo:
            ws.delete_rows(row)
    dest = WORK / f"current_{batch.stem}.xlsx"  # a new name per batch, so Claude never reuses an old read
    wb.save(dest)
    wb.close()
    return dest


def run_batch(page, batch, header, state):
    products = batch_products(batch)
    todo = [s for s in products if s not in state["done"]]
    for s in [s for s in todo if unclear_set(s)]:
        skip_product(s, state, "set of two products with no clear total net weight")
        todo.remove(s)
    if not todo:
        log(f"{batch.name}: already done")
        return
    log(f"{batch.name}: {len(todo)} products to do")
    sheet = remaining_batch_file(batch, set(todo))
    log(f"  {batch.name}: not uploading. Claude will read {len(todo)} products from {sheet}")
    prompt = (
        f"{CFG['first_prompt']}. The job folder is already allowed in this chat. "
        f"Do not ask for folder access again and do not ask me to upload any file. "
        f"Read this Excel file yourself and use only the products in it: {sheet}. "
        f"Start with {todo[0]}. When you need a product's images, read the image folder I give you. "
        f"Do not ask me to upload the images."
    )
    try:
        first_folder = find_images(todo[0], products.get(todo[0]))[0].parent
        prompt += f" Start by opening every image of {todo[0]} in this folder: {first_folder}."
    except ImagesNotFound:
        pass
    use_desktop_chat(page)
    time.sleep(2)
    existing = read_response(page)
    unsaved = existing and is_result(existing) and mentioned_skus(existing["text"], todo)
    if unsaved and not existing.get("streaming"):
        log("  this desktop chat already has a result. Verifying it and uploading its images to CDN. Not sending the prompt again.")
        seen = 0
    else:
        select_model(page)
        fresh = isinstance(page, DesktopChat) and CFG.get("new_chat_per_batch", True)
        opened_new = False
        if fresh:
            log(f"  opening a new chat in {DESKTOP_PROJECT} with the job folder {JOB_DIR.name} for {batch.name}")
            try:
                opened_new = bool(page.new_chat(DESKTOP_PROJECT, JOB_DIR))
            except RuntimeError as e:
                log(f"  could not open a new session ({e}); sending in the open {DESKTOP_PROJECT} chat")
                opened_new = False
        send(page, prompt, click=not opened_new)
        seen = (existing or {}).get("count") or 0
    pending = lambda: [s for s in products if s not in state["done"]]  # the output CSV decides what is done
    asked_sku = None
    nudges = 0

    def nudge(message, why):
        nonlocal nudges
        nudges += 1
        stuck = pending()
        if nudges > MAX_NUDGES and stuck and is_set(stuck[0]):
            skip_product(stuck[0], state, f"set of two products, {why}")
            nudges = 0
            if pending():
                send(page, f"Skip {stuck[0]}, it will not be listed. Please continue with {pending()[0]}.")
            return
        if nudges > MAX_NUDGES:
            raise SystemExit(f"{batch.name} is not complete ({why}). Not finished: {', '.join(pending())}. "
                             f"The bot stopped instead of moving to the next batch. Click Resume to try again.")
        send(page, message)

    image_sends = {}  # SKU -> how often its images were sent in this batch
    cat_asks = {}  # SKU -> broad Shopify categories a deeper one was asked for
    color_asks = {}  # SKU -> how often one official color was asked for
    brand_asks = {}  # SKU -> how often Claude was asked to remove a brand name from the text
    chat_images = 0  # images sent in this chat (Claude allows 100 per chat)
    template_sends = 0
    while pending():
        r = wait_done(page, seen)
        seen = r["count"]
        text = r["text"]
        log(f"  chat: {page.url}")
        if LIMIT_RE.search(text) and not is_result(r):
            sleep_for_limit(text)
            seen = r["count"]
            send(page, "continue")
            continue
        if is_result(r) and other_template(r):
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            log(f"  Claude used a different Shopify template for {who} (Handle, Body (HTML), Variant SKU ...) "
                f"- asking for the project format")
            dump(f"other_template_{int(time.time())}", r)
            cols = ", ".join(f"{i} {h}" for i, h in enumerate(header[:61], 1))
            nudge(f"The table for {who} does not use the project template. Please send the full result for {who} "
                  f"again in the exact project format: the '# | Column | Value' table with these 61 columns in this "
                  f"order: {cols}. Then the Description, Bullets, FAQ, Specifications and the image table as before.",
                  f"Claude used a different template for {who}")
            continue
        problem = parse_problem(r, header) if is_result(r) else None
        if problem:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            log(f"  result for {who} cannot be read ({problem}) - asking Claude for the full result")
            dump(f"incomplete_{int(time.time())}", r)
            nudge(f"The result for {who} is not complete ({problem}). Please send the full result for {who} again "
                  f"in the project format: the '# | Column | Value' table with all 61 columns in template order "
                  f"(every column, also the blank ones, not only key columns), then the Description, Bullets, FAQ, "
                  f"Specifications and the image table with one row for every image in its folder.",
                  f"Claude sent an incomplete result for {who}")
            continue
        empty = missing_required(r, header) if is_result(r) else []
        if empty:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            log(f"  result for {who} has empty required columns ({', '.join(empty)}) - asking Claude to fill them")
            nudge(f"In the result for {who} these columns are empty or not filled in: {', '.join(empty)}. "
                  f"Please fill them yourself from the product details and images (not 'Aap batao' and not blank) "
                  f"and send the full result for {who} again in the same format.",
                  f"Claude left required columns empty for {who}")
            continue
        wrong = bad_categories(r, header) if is_result(r) else []
        if wrong:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            log(f"  result for {who} has categories outside the official lists - asking Claude to correct them")
            nudge(f"In the result for {who}: {'; '.join(wrong)}. Please use an exact category name from the "
                  f"official list (shopify_categories.txt for column 5, google_categories.txt for column 45, both in the "
                  f"project files), do not invent "
                  f"deeper levels, and send the full result for {who} again in the same format.",
                  f"Claude used categories that are not in the official lists for {who}")
            continue
        broad = broad_category(r, header) if is_result(r) else None
        if broad:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            cat, subs = broad
            asked = cat_asks.setdefault(who, [])
            if cat in asked:
                log(f"  Claude kept the Shopify category '{cat}' for {who} after being asked - accepting it")
            elif len(asked) >= 2:
                log(f"  Shopify category '{cat}' for {who} is still broad after 2 asks - keeping it")
            else:
                asked.append(cat)
                log(f"  Shopify category '{cat}' for {who} is too broad ({len(subs)} sub-categories) - asking for a deeper one")
                nudge(f"The Product category (column 5) for {who} is '{cat}', which may be too broad. Pick the most "
                      f"specific Shopify category that fits this product. Its sub-categories are: {'; '.join(subs[:60])}. "
                      f"Go deeper until the category has no more sub-categories, or until none fits better. If none of "
                      f"the sub-categories fits, keep '{cat}'. Use the exact line from shopify_categories.txt in the "
                      f"project files and send the full result for {who} again in the same format.",
                      f"Claude used a too broad Shopify category for {who}")
                continue
        shade = unclear_color(r, header) if is_result(r) else None
        if shade is not None:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            color_asks[who] = color_asks.get(who, 0) + 1
            if color_asks[who] <= 2:
                log(f"  color '{shade}' for {who} is not one official Shopify color - asking for one")
                nudge(f"The Color column for {who} is '{shade}'. Shopify accepts one color only, from this "
                      f"official list: {', '.join(color.ALLOWED)}. Look at the photos and write the one main color "
                      f"of the product (no Multicolor, no 'Natural', no two colors). Send the full result for {who} "
                      f"again in the same format.",
                      f"Claude used a color that is not an official Shopify color for {who}")
                continue
            log(f"  color '{shade}' for {who} is still not one official color after 2 asks - the bot picks it")
        if is_result(r) and UNSEEN_IMAGES_RE.search(text):
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            log(f"  Claude did not look at the photos of {who} - giving the image folder, not saving")
            try:
                files = find_images(who, products.get(who))
            except ImagesNotFound as e:
                raise SystemExit(
                    f"ERROR - IMAGE FOLDER NOT FOUND for SKU {who} ({batch.name}). {e}. "
                    f"Claude could not see the photos of {who}, so the bot stopped here.")
            folder = files[0].parent
            asked_sku = who
            image_sends[who] = image_sends.get(who, 0) + 1
            if image_sends[who] > 3:
                raise SystemExit(f"Claude was given the image folder of {who} {image_sends[who]} times and still "
                                 f"did not look at the photos. The bot stopped. Check that this folder is inside "
                                 f"the project folder: {folder}")
            nudge(f"You did not look at the photos of {who}. Do not save a listing from the sheet text only. "
                  f"The image folder is inside the job folder. Do not upload. Open and look at every image in "
                  f"this folder: {folder}. Then send the full SEO result for {who} again, with alt text that "
                  f"matches each photo, and a Shopify category from the official list (not only the top level).",
                  f"Claude did not look at the photos of {who}")
            continue
        short = short_images(r, header, products, asked_sku) if is_result(r) else None
        if short:
            who, named, have = short
            log(f"  result for {who} names {named} images but the folder has {have} - asking Claude for all of them")
            nudge(f"The image table for {who} has only {named} images, but its images folder has {have}. "
                  f"Please look at all {have} images in the folder and send the full result for {who} again "
                  f"with one image table row for every image.",
                  f"Claude named only {named} of {have} images for {who}")
            continue
        logo = brand_on_images(r, header) if is_result(r) else None
        written = brand_in_text(r, header) if is_result(r) and not logo else None
        if written:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            brand_asks[who] = brand_asks.get(who, 0) + 1
            if brand_asks[who] <= 1:
                log(f"  result for {who} contains the brand name '{written}' - asking Claude to remove it")
                nudge(f"The result for {who} contains the brand name '{written}'. Do not write any brand name "
                      f"(Costway, Gymax, Goplus, Honey Joy, Babyjoy, Tangkula, Topbuy) anywhere: not in the title, "
                      f"SEO title, SEO description, tags, description, bullets or FAQ. Send the full result for "
                      f"{who} again in the same format.",
                      f"Claude wrote the brand name '{written}' for {who}")
                continue
            logo = written
        if logo:
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            skip_product(who, state, f"brand name '{logo}' is on its images or stayed in the text")
            asked_sku = None
            nudges = 0
            todo_now = pending()
            if not todo_now:
                break
            nxt = todo_now[0]
            try:
                nxt_folder = find_images(nxt, products.get(nxt))[0].parent
                send(page, f"Skip {who}, it will not be listed. {CFG['next_message']}\nDo not upload. Read every "
                           f"image of {nxt} from this folder: {nxt_folder}. Then send the full SEO result for {nxt}.")
            except ImagesNotFound:
                send(page, f"Skip {who}, it will not be listed. Please continue with {nxt}.")
            continue
        if is_result(r):
            sku, nrows = save_result(r, header, products, state, asked_sku)
            asked_sku = None
            todo_now = pending()
            if nrows:
                nudges = 0
                progress(state, sku)
                log(f"  DONE {sku} ({nrows} rows) - {len(todo_now)} left in {batch.name}")
            if CFG.get("max_products") and len(state["done"]) >= CFG["max_products"]:
                raise SystemExit(f"Stopped after {CFG['max_products']} product(s) (max_products in config.json).")
            if not todo_now:
                break
            if nrows:
                nxt = todo_now[0]
                log(f"  asking Claude for the next product ('{CFG['next_message']}')")
                try:
                    nxt_folder = find_images(nxt, products.get(nxt))[0].parent
                    send(page, f"{CFG['next_message']}\nDo not upload. Read every image of {nxt} from this "
                               f"folder: {nxt_folder}. Then send the full SEO result for {nxt}.")
                except ImagesNotFound:
                    send(page, CFG["next_message"])
            else:
                nudge(f"{sku} was already completed earlier. Please continue with {todo_now[0]}.",
                      f"Claude repeated {sku}")
            continue
        if TEMPLATE_ASK_RE.search(text) and not is_result(r):
            template_sends += 1
            if template_sends > 2:
                raise SystemExit("Claude keeps asking for the product template. The bot stopped instead of sending it "
                                 "again. Check the Claude chat, then click Resume.")
            tpl = OUTPUT_CSV.parent / "product_template.csv"
            with open(tpl, "w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f).writerow(header[:61])
            who = asked_sku or (mentioned_skus(text, pending()) or pending())[0]
            log(f"  Claude asked for the product template - giving the path of {tpl.name}, not uploading it")
            send(page, f"Do not upload. Read the 61 column headers yourself from this file: {tpl}. "
                       f"Then send the full listing for {who} in that exact order.")
            continue
        if IMAGE_ASK_RE.search(text):
            todo_now = pending()
            named = mentioned_skus(text, list(products))
            sku = next((s for s in named if s in todo_now), None)
            if sku is None and named:
                log(f"  Claude asked for the images of {named[0]}, which is already completed - "
                    f"asking it to continue with {todo_now[0]}")
                nudge(f"{named[0]} is already completed. Please continue with {todo_now[0]}.",
                      f"Claude asked again for the finished SKU {named[0]}")
                continue
            if sku is None:
                if len(todo_now) > 1:
                    log("  Claude asked for images without naming the SKU - asking which one")
                    nudge(f"Which SKU do you need the images for? Not finished yet: {', '.join(todo_now)}.",
                          "Claude did not say which SKU it needs images for")
                    continue
                sku = todo_now[0]
                log(f"  Claude did not name the SKU, but only {sku} is left in {batch.name}")
            asked_sku = sku
            log(f"  Claude asked for the images of {sku}")
            try:
                files = find_images(sku, products.get(sku))
            except ImagesNotFound as e:
                raise SystemExit(
                    f"ERROR - IMAGE FOLDER NOT FOUND for SKU {sku} ({batch.name}). {e}. "
                    f"Claude is waiting for the images of {sku}, so the bot stopped here. "
                    f"Add the images (folder named {sku}, or the 'Images Folder' path in the sheet) and run the bot again; "
                    f"it will continue from {sku}.")
            folder = files[0].parent
            total = len([p for p in folder.iterdir() if p.suffix.lower() in (".webp", ".png", ".jpg", ".jpeg")])
            log(f"  image folder for {sku}: {folder} ({total} images). Giving Claude the path, not uploading.")
            image_sends[sku] = image_sends.get(sku, 0) + 1
            if image_sends[sku] > 3:
                raise SystemExit(f"Claude asked for the images of {sku} {image_sends[sku]} times and did not read the folder. "
                                 f"The bot stopped instead of uploading them. Check that this folder is inside the project folder.")
            send(page, f"Do not upload. Read the images of {sku} yourself from this folder: {folder}. "
                       f"Then send the full SEO result for {sku}.")
            log(f"  path given for {sku} - now checking Claude's result")
            continue
        if NOTHING_LEFT_RE.search(text):
            todo_now = pending()
            log(f"  Claude says nothing is left, but {len(todo_now)} SKUs of {batch.name} are not done: "
                f"{', '.join(todo_now)} - asking it to continue")
            nudge(f"These SKUs from the sheet are not finished yet: {', '.join(todo_now)}. "
                  f"Please continue with {todo_now[0]}.", "Claude said nothing is left")
            continue
        dump(f"unknown_{int(time.time())}", r)
        todo_now = pending()
        log(f"  Claude sent no result (reply started with {text[:80]!r}) - asking for {todo_now[0]}")
        nudge(f"Please send the full SEO result for {todo_now[0]} now, in the project format. "
              f"Not finished yet in {batch.name}: {', '.join(todo_now)}.",
              f"Claude sent no result (reply started with {text[:80]!r})")


def main():
    header = read_header()
    load_calculator()
    sync_types_from_output()
    for path in (OUTPUT_CSV, PENDING_CSV):
        if path.exists():
            master_store.sync_csv(path, os.environ.get("BOT_JOB", ""), os.environ.get("BOT_SCRAPE_FILE", ""), log)
    image_api.setup(log, wait_for_internet)
    log("Bunny image upload: " + (f"on - images are made {image_api.size()}x{image_api.size()} WebP, "
                                   f"uploaded, and their links filled in" if image_api.enabled()
                                   else "off (Bunny settings missing in file.env) - image URLs stay blank"))
    natural = lambda p: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.name)]
    batches = sorted(Path(CFG["batch_folder"]).glob("batch*.xlsx"), key=natural)
    if CFG.get("only_batches"):  # leave empty to run every batch
        batches = [b for b in batches if b.name in CFG["only_batches"]]
    log("batches:", ", ".join(b.name for b in batches))
    if not batches:
        raise SystemExit(f"No batch*.xlsx files found in {CFG['batch_folder']}")
    for b in batches:
        for sku in batch_products(b):
            if sku not in ALL_SKUS:
                ALL_SKUS.add(sku)
                ALL_ORDER.append(sku)
    left_out = skipped_skus()
    if left_out:
        log(f"These products were left after 3 resumes and will be skipped: {', '.join(left_out)}")
    first = load_state()
    if first["done"]:
        progress(first)
        last = next((s for s in reversed(first["done"]) if s in ALL_SKUS), "none")
        todo = [s for s in ALL_ORDER if s not in set(first["done"])]
        log(f"Resuming: last saved product {last}. {len(todo)} products left"
            + (f", continuing from {todo[0]}." if todo else "."))
    attempt = 0
    while True:
        state = load_state()  # the output CSV is the record of what is finished
        progress(state)
        wait_for_internet()
        try:
            _finished, remaining = write_batch_log(batches, state)
            if not remaining:
                log("Every batch is already in the output file. Nothing to upload.")
            else:
                page = DesktopChat(REPLY_FILE, log)
                for k, b in enumerate(remaining):
                    if k:
                        log(f"--- {remaining[k - 1].name} done, next batch is {b.name} ---")
                        write_batch_log(batches, state)
                    run_batch(page, b, header, state)
                    verify_batch(b)
                write_batch_log(batches, state)
            flush_pending(header)
            record_types([], quiet=True)
            saved = load_state()["done"]
            missing = [s for s in ALL_ORDER if s not in saved]
            if missing:
                raise SystemExit(f"Final check failed: {len(missing)} products are not in {OUTPUT_CSV.name} "
                                 f"({', '.join(missing)}). Click Resume to make them.")
            print("@@PROGRESS " + json.dumps({"done": len(ALL_SKUS), "total": len(ALL_SKUS), "item": ""}), flush=True)
            log(f"Final check: all {len(ALL_SKUS)} products of {len(batches)} batches are in {OUTPUT_CSV.name}.")
            log("All batches finished.")
            return
        except Exception as e:
            # connection loss, timeouts, closed Chrome/page, page glitches: retry from the output file.
            # Deliberate stops (SystemExit: missing images, parse failure...) are not caught here.
            if isinstance(e, (ImportError, SyntaxError, NameError, AttributeError)):
                raise  # real code bugs: retrying will not help
            if isinstance(e, ChatFull):
                log(f"  {e} - opening a new chat and continuing from the last SKU saved in {OUTPUT_CSV.name}")
                continue  # a full chat is normal for big batches and does not count as an interruption
            if isinstance(e, NetworkLost) or not internet_ok():
                log(f"Network problem ({type(e).__name__}: {str(e)[:150]})")
                wait_for_internet()
                log(f"Continuing from the last SKU saved in {OUTPUT_CSV.name}...")
                continue  # outages do not count as interruptions
            if isinstance(e, DesktopClosed):
                stop_run("The Claude Desktop window was closed. Open Claude Desktop on the SEO chat, then click Resume.")
            if browser_closed(e):
                stop_run("The Claude Chrome window was closed. Click Resume to continue from the last saved product.")
            attempt += 1
            if attempt >= 5:
                raise SystemExit("Too many interruptions (5) - stopping. Click Resume to continue from the output file.")
            log(f"Interrupted ({type(e).__name__}: {str(e)[:150]}) - attempt {attempt}/5. "
                f"Waiting 20s, then continuing from the last SKU saved in {OUTPUT_CSV.name}...")
            time.sleep(20)


DESKTOP_PORT = int(CFG.get("desktop_port") or 9333)
DESKTOP_PROJECT = CFG.get("desktop_project") or "P&P Website Ecommerce"


def saved_chat_title():
    """The desktop chat title to reopen. Web chat URLs are not used."""
    if not CHAT_URL_FILE.is_file():
        return ""
    text = CHAT_URL_FILE.read_text(encoding="utf-8").strip()
    if text.startswith("title:"):
        return text.split(":", 1)[1].strip()
    return ""


def remember_desktop(page):
    try:
        title = (page.title() or "").strip()
    except Exception:
        title = ""
    if not title or title.lower() in ("claude", "new chat"):
        return ""
    CHAT_URL_FILE.write_text("title:" + title, encoding="utf-8")
    log(f"  this desktop chat will be reused: {title}")
    return title


def use_desktop_chat(page):
    """Open the same project chat inside Claude Desktop. Never open claude.ai in Chrome."""
    log("  using Claude Desktop, not the Chrome website")
    if isinstance(page, DesktopChat):
        page.focus()
        log(f"  desktop chat is open. Claude saves each answer to {REPLY_FILE.name}, the bot reads it from there")
        return
    box = page.locator('div[contenteditable="true"]')
    if not box.count():
        project = page.get_by_text(DESKTOP_PROJECT, exact=True)
        if project.count():
            project.first.click()
            time.sleep(1.5)
        title = saved_chat_title()
        if title:
            chat = page.get_by_text(title, exact=False)
            if chat.count():
                chat.first.click()
                time.sleep(1.5)
    page.wait_for_selector('div[contenteditable="true"]', timeout=30000)
    remember_desktop(page)
    log("  desktop chat is open")


def desktop_page(browser):
    """The Claude Desktop window. A new browser tab is not opened."""
    for context in browser.contexts:
        for open_page in context.pages:
            url = open_page.url or ""
            if url.startswith("devtools:"):
                continue
            log(f"  Claude Desktop page: {url or '(desktop window)'}")
            return open_page
    raise SystemExit("Claude Desktop is open but its chat page was not found.")


def connect_desktop(p):
    """Attach to Claude Desktop the same way the bot used to attach to Chrome."""
    url = f"http://127.0.0.1:{DESKTOP_PORT}"
    exe = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "WindowsApps" / "claude-desktop.exe"

    def attach():
        return p.chromium.connect_over_cdp(url)

    try:
        return attach()
    except Exception:
        if not exe.is_file():
            raise SystemExit(f"Claude Desktop was not found at {exe}")
        raise SystemExit(
            "Claude Desktop is open, but this app does not allow the bot to read its chat the way Chrome did. "
            "The bot did not switch back to the website.")


if __name__ == "__main__":
    log("=== bot started ===")
    try:
        main()
    except SystemExit as e:  # a deliberate stop (missing images, parse failure, ...): record the reason
        if e.code not in (None, 0, STOP_EXIT_CODE):
            log(f"STOPPED: {e.code}")
        raise
    except BaseException:
        log("CRASH:\n" + traceback.format_exc())
        raise
