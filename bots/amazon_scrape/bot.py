"""Amazon product scraper.

Reads an Excel file (column A = SKU, column B = Amazon link). One row of option
boxes, such as colour, edition or size, stays on the product already open. A
separate row of boxes underneath that first row is a variation listing and is
not scraped; it goes to variations_listings.xlsx.

Output columns match the eBay scraper: fixed columns, one column per product-detail
label, then the description columns.
"""
import json
import os
import random
import re
import socket
import sys
import time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

BASE = Path(__file__).parent
sys.path.insert(0, str(BASE.parent.parent))
import master_store  # noqa: E402
INPUT_FILE = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "input.xlsx"
OUTPUT_FILE = Path(os.environ.get("BOT_OUTPUT_FILE") or BASE / "output.xlsx")
PROFILE_DIR = Path(os.environ.get("BOT_CHROME_PROFILE") or Path(__file__).resolve().parents[2] / "browser_profiles" / "amazon")
IMAGES_DIR = Path(os.environ.get("BOT_IMAGES_DIR") or BASE / "images")
RUN_STAMP = time.strftime("%H%M%S")

FIXED_COLS = [
    "SKU", "Link", "Status", "Item Number", "Variation ID", "Variation Stock", "Variation Note",
    "Title", "Price", "Shipping", "Seller", "Condition", "Category", "Image Count",
    "Images Downloaded", "Images Folder", "Image Links",
]
SKIP_SPECIFICS = {"Condition", "Category", "ASIN"}
TAIL_COLS = [
    "Description Features", "Description Specification", "Description Package Included",
    "Description Note", "Description Tables", "Description Full Text",
]
SIDE_FILES = {"variations": "variations_listings.xlsx", "ended": "ended_listings.xlsx"}
SIDE_COLS = ["SKU", "Link", "Reason"]
DUP_FILE = "duplicates.xlsx"
DUP_COLS = ["SKU", "Link", "Same as SKU"]
KIND_LABEL = {"complete": "Complete", "variations": "Variations", "ended": "Ended", "duplicate": "Duplicates"}
NO_LINK = "No valid Amazon link in the input file"
MAX_ATTEMPTS = 3
STOP_EXIT_CODE = 4

VARIATION_JS = r"""
() => {
  const one = (s) => (s || '').replace(/[\u200e\u200f\u00a0]/g, ' ').replace(/\s+/g, ' ').trim();
  const noise = /^(size chart|currently unavailable\.?|see available options|←|→|\d+)$/i;
  const rows = [];
  document.querySelectorAll('[id^="variation_"], [id^="inline-twister-row-"]').forEach(el => {
    const id = el.id.replace(/^variation_/, '').replace(/^inline-twister-row-/, '');
    const label = one((el.querySelector('.a-form-label, label, .a-color-secondary') || {}).innerText || id).split('\n')[0];
    const asins = [...new Set([...el.querySelectorAll('[data-asin], [data-defaultasin]')]
      .map(n => n.getAttribute('data-defaultasin') || n.getAttribute('data-asin') || '')
      .filter(v => /^[A-Z0-9]{10}$/i.test(v)))];
    const texts = [];
    el.querySelectorAll('li, option').forEach(n => {
      const t = one(n.getAttribute('title') || n.innerText || '');
      if (!t || t.length > 60 || noise.test(t) || /size chart|^\$|percent savings/i.test(t)) return;
      if (!texts.includes(t)) texts.push(t);
    });
    const count = Math.max(asins.length, texts.length);
    const name = (label.replace(/:$/, '').slice(0, 40) || id);
    if (count > 1) rows.push({id, label: name, count, skip: /colou?r|edition/i.test(id + ' ' + name)});
  });
  // The first row of boxes is the open product. A separate row of boxes below it is a variation.
  return rows.filter((row, index) => index > 0 && !row.skip).map(({id, label, count}) => ({id, label, count}));
}
"""

PAGE_JS = r"""
() => {
  const one = (s) => (s || '').replace(/[\u200e\u200f\u00a0]/g, ' ').replace(/\s+/g, ' ').trim();
  const names = ['item details', 'additional details', 'features & specs', 'style', 'measurements'];
  const panels = [];
  for (const name of names) {
    const link = [...document.querySelectorAll('a[aria-expanded]')].find(a => one(a.innerText).toLowerCase() === name);
    if (!link) continue;
    if (link.getAttribute('aria-expanded') !== 'true') link.click();
    const panel = link.parentElement?.nextElementSibling || link.closest('div')?.nextElementSibling;
    panels.push({name: one(link.innerText), text: (panel?.innerText || '').trim()});
  }
  document.querySelectorAll('#productDetails_feature_div a[aria-expanded="false"], #prodDetails a[aria-expanded="false"]').forEach(a => {
    if (one(a.innerText).length < 40) a.click();
  });
  const specs = [];
  const add = (k, v) => {
    k = one(k).replace(/:$/, '');
    v = one(v);
    if (k && v && k.length < 90) specs.push([k, v]);
  };
  const root = document.querySelector('#productDetails_feature_div') || document.querySelector('#prodDetails');
  if (root) {
    root.querySelectorAll('tr').forEach(tr => {
      const cells = [...tr.querySelectorAll('th, td')];
      if (cells.length >= 2) add(cells[0].innerText, cells.slice(1).map(c => c.innerText).join(' '));
    });
  }
  if (!specs.length) {
    for (const panel of panels) {
      for (const line of panel.text.split('\n')) {
        const parts = line.split('\t');
        if (parts.length >= 2) add(parts[0], parts.slice(1).join(' '));
      }
    }
  }
  const sizeOptions = [];
  document.querySelectorAll('#variation_size_name li, [id^="inline-twister-row-size_name"] li').forEach(li => {
    const t = one(li.innerText);
    if (t && t.length < 60 && !/size chart/i.test(t) && !sizeOptions.includes(t)) sizeOptions.push(t);
  });
  const selectedSize = one(document.querySelector('#inline-twister-expanded-dimension-text-size_name, #variation_size_name .selection')?.innerText || '');
  const selectedColour = one(document.querySelector('[id^="inline-twister-expanded-dimension-text-color_name"], #variation_color_name .selection')?.innerText || '');
  const scripts = [...document.scripts].map(s => s.textContent || '').find(t => t.includes("A.$.parseJSON('")) || '';
  let images = [];
  const key = "A.$.parseJSON('";
  const at = scripts.indexOf(key);
  if (at >= 0) {
    const raw = scripts.slice(at + key.length);
    const end = raw.indexOf("')");
    try {
      images = JSON.parse(raw.slice(0, end)).filter(item => item.hiRes && item.variant).map(item => item.hiRes);
    } catch (e) {}
  }
  if (!images.length) {
    const landing = document.querySelector('#landingImage');
    const oneImage = landing?.getAttribute('data-old-hires') || landing?.currentSrc || '';
    if (oneImage) images = [oneImage];
  }
  return {
    asin: (document.querySelector('input#ASIN, input[name="ASIN"]')?.value || '').toUpperCase(),
    title: one(document.querySelector('#productTitle')?.innerText || ''),
    price: one((document.querySelector('#corePrice_feature_div, #corePriceDisplay_desktop_feature_div') || document).querySelector('.a-price .a-offscreen')?.innerText || ''),
    shipping: one(document.querySelector('#deliveryBlockMessage, #mir-layout-DELIVERY_BLOCK')?.innerText || ''),
    seller: one(document.querySelector('#sellerProfileTriggerId')?.innerText || ''),
    category: [...document.querySelectorAll('#wayfinding-breadcrumbs_feature_div li')].map(li => one(li.innerText)).filter(t => t && t !== '\u203a' && t !== '›').join(' > '),
    bullets: [...document.querySelectorAll('#feature-bullets li')].map(li => one(li.innerText)).filter(t => t && !/see more product details|see less/i.test(t)),
    warning: [...document.querySelectorAll('.a-alert-warning')].map(el => one(el.innerText)).find(t => /warning|choking|hazard/i.test(t)) || '',
    safety: one(document.querySelector('#important-information, #importantInformation_feature_div')?.innerText || ''),
    specs, panels, sizeOptions, selectedSize, selectedColour, images
  };
}
"""


def progress(done, total, item="", counts=None, last="", next_=""):
    print("@@PROGRESS " + json.dumps({"done": done, "total": total, "item": item, "counts": counts,
                                      "last": last, "next": next_}), flush=True)


def status(state, message=""):
    print("@@STATUS " + json.dumps({"state": state, "until": None, "message": message}), flush=True)


def internet_ok():
    for host, port in (("www.amazon.com.au", 443), ("1.1.1.1", 443)):
        try:
            socket.create_connection((host, port), timeout=5).close()
            return True
        except OSError:
            continue
    return False


def wait_for_internet():
    if internet_ok():
        return
    print("  The internet connection is down. The bot is paused and continues when it is back...")
    status("offline", "No internet connection. The bot is paused and continues automatically "
                      "from the last completed listing when the connection is back.")
    while not internet_ok():
        time.sleep(5)
    print("  The internet connection is back. Continuing.")
    status("running")


def first_line(error):
    return (str(error).strip().splitlines() or [type(error).__name__])[0][:300]


def stop_run(reason):
    print(f"STOPPED: {reason}")
    status("stopped", reason)
    raise SystemExit(STOP_EXIT_CODE)


def browser_closed(error, page):
    text = str(error).lower()
    return (page.is_closed() or type(error).__name__ == "TargetClosedError"
            or "has been closed" in text or "target closed" in text or "browser has disconnected" in text)


def asin_of(url):
    match = re.search(r"/(?:dp|gp/product)/([A-Z0-9]{10})", url, re.I)
    return match.group(1).upper() if match else ""


def make_template():
    wb = Workbook()
    ws = wb.active
    ws.append(["SKU", "Link"])
    ws.append(["SKU-001", "https://www.amazon.com.au/dp/B0CTWHSSM8"])
    wb.save(INPUT_FILE)
    print(f"{INPUT_FILE.name} was not found, so a template was created. Fill in SKU and Link, then run the bot again.")


def read_input():
    ws = load_workbook(INPUT_FILE, read_only=True).active
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0 or not row or not row[1]:
            continue
        rows.append((str(row[0] or "").strip(), str(row[1]).strip()))
    return rows


def wait_if_blocked(page):
    for n in range(40):
        if page.locator("#productTitle").count():
            return
        title = (page.title() or "").lower()
        if n == 0 and re.search(r"robot check|captcha|enter the characters", title):
            print("  Amazon is asking for verification. Solve it in the browser window; the bot is waiting...")
        page.wait_for_timeout(3000)


def clean_reviews(value):
    stars = re.search(r"(\d(?:\.\d)?)\s*out of 5 stars", value, re.I)
    count = re.search(r"\(([\d,]+)\)", value)
    if not stars:
        return value
    return f"{stars.group(1)} out of 5 stars" + (f" ({count.group(1)})" if count else "")


def scrape(page, url):
    expected = asin_of(url)
    page.goto(url, wait_until="domcontentloaded", timeout=120000)
    wait_if_blocked(page)
    try:
        page.wait_for_selector("#productTitle", timeout=45000)
    except Exception:
        if "page not found" in (page.title() or "").lower() or not page.locator("#productTitle").count():
            return {"Title": "", "_skip": "listing ended"}, {}
        raise
    variations = page.evaluate(VARIATION_JS)
    if variations:
        summary = "; ".join(f"{item['label']} ({item['count']})" for item in variations)
        print(f"  Variations: {summary}")
        return {"Title": "", "_skip": "variations listing"}, {}
    for _ in range(8):
        page.mouse.wheel(0, 1400)
        page.wait_for_timeout(250)
    try:
        link = page.locator("#seeMoreDetailsLink")
        if link.count():
            link.scroll_into_view_if_needed(timeout=8000)
            link.click(timeout=8000)
            page.wait_for_timeout(600)
    except Exception:
        pass
    data = page.evaluate(PAGE_JS)
    page.wait_for_timeout(400)
    data = page.evaluate(PAGE_JS)
    if data["asin"] and expected and data["asin"] != expected:
        raise RuntimeError(f"Page showed ASIN {data['asin']} instead of the link ASIN {expected}")

    spec_map = {}
    for key, value in data["specs"]:
        if key == "Customer Reviews":
            value = clean_reviews(value)
        spec_map.setdefault(key, value)
    package = next((spec_map[k] for k in spec_map if re.search(r"included|in the box|package", k, re.I)), "")
    features = "\n".join(data["bullets"])
    note = "\n".join(part for part in (data["warning"], data["safety"]) if part)
    colour = data["selectedColour"] or spec_map.get("Color") or spec_map.get("Colour") or ""
    note_bits = []
    if colour:
        note_bits.append(f"Selected colour {colour} only. Other colour ASINs were not opened.")
    if data["selectedSize"]:
        note_bits.append(f"Size on this page: {data['selectedSize']}.")
    row = {
        "Item Number": data["asin"] or expected,
        "Title": data["title"],
        "Price": data["price"],
        "Shipping": data["shipping"],
        "Seller": data["seller"],
        "Condition": spec_map.get("Condition", "New"),
        "Category": spec_map.get("Category", "") or data["category"],
        "Variation Note": " ".join(note_bits),
        "Image Links": "\n".join(dict.fromkeys(data["images"])),
        "Image Count": len(dict.fromkeys(data["images"])),
        "Description Features": features,
        "Description Specification": "\n".join(f"{k}: {v}" for k, v in spec_map.items() if k not in SKIP_SPECIFICS),
        "Description Package Included": package,
        "Description Note": note,
        "Description Tables": "\n\n".join(f"{panel['name']}\n{panel['text']}" for panel in data["panels"] if panel.get("text")),
        "Description Full Text": features,
    }
    return row, {k: v for k, v in spec_map.items() if k not in SKIP_SPECIFICS}


def safe_name(name):
    return re.sub(r'[<>:"/\\|?*\s]+', "_", name).strip("._") or "NO_SKU"


def download_images(request, sku, urls):
    folder = IMAGES_DIR / safe_name(sku)
    folder.mkdir(parents=True, exist_ok=True)
    saved = 0
    for i, url in enumerate(urls, 1):
        target = folder / f"{safe_name(sku)}-{i}.jpg"
        if target.exists() and target.stat().st_size > 0:
            saved += 1
            continue
        response = request.get(url, timeout=180000)
        if response.ok:
            target.write_bytes(response.body())
            saved += 1
        else:
            print(f"  Image {i} failed to download (HTTP {response.status})")
    return saved, folder


def row_kind(row):
    title = str(row.get("Title", "")).strip().lower()
    status_text = str(row.get("Status", "")).strip().lower()
    reason = str(row.get("Reason", "")).strip().lower()
    if reason == "duplicate":
        return "duplicate"
    if "variation" in reason or "variations listing" in (title, status_text):
        return "variations"
    if status_text not in ("", "ok"):
        return "ended"
    return "complete"


def kind_counts(done_rows):
    counts = {label: 0 for label in KIND_LABEL.values()}
    for rows in done_rows.values():
        if rows:
            counts[KIND_LABEL[row_kind(rows[0])]] += 1
    return counts


def resume_point(jobs, done_rows):
    nxt = next((i for i in range(len(jobs)) if i not in done_rows), None)
    last = (len(jobs) if nxt is None else nxt) - 1
    label = lambda i: f"#{i + 1} {jobs[i][0]} (Excel row {i + 2})"
    return (label(last) if last >= 0 else ""), (label(nxt) if nxt is not None else "")


def report(jobs, done_rows, item=""):
    last, nxt = resume_point(jobs, done_rows)
    progress(len(done_rows), len(jobs), item, kind_counts(done_rows), last, nxt)


def save_sheet(path, title, headers, rows, wide=()):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in rows:
        ws.append([str(row.get(header, "") or "")[:32000] for header in headers])
    for i, header in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = 60 if header in wide else 22
    for excel_row in ws.iter_rows(min_row=2):
        for cell in excel_row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    try:
        wb.save(path)
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{RUN_STAMP}.xlsx")
        wb.save(alt)
        print(f"  {path.name} is open in Excel, so the data was saved to {alt.name} instead (please close Excel)")


def write_output(results, spec_names):
    groups = {kind: [] for kind in KIND_LABEL}
    for row in results:
        groups[row_kind(row)].append(row)
    save_sheet(OUTPUT_FILE, "Products", FIXED_COLS + spec_names + TAIL_COLS, groups["complete"],
               wide=TAIL_COLS + ["Image Links", "Title"])
    save_sheet(OUTPUT_FILE.with_name(DUP_FILE), "Duplicates", DUP_COLS, groups["duplicate"])
    for kind, name in SIDE_FILES.items():
        rows = [{"SKU": row.get("SKU", ""), "Link": row.get("Link", ""),
                 "Reason": row.get("Reason") or row.get("Title") or row.get("Status") or ""} for row in groups[kind]]
        save_sheet(OUTPUT_FILE.with_name(name), "Listings", SIDE_COLS, rows)
    master_store.append_scrap(
        FIXED_COLS + spec_names + TAIL_COLS, groups["complete"], os.environ.get("BOT_JOB", ""), print)


def read_rows(path):
    if not path.exists():
        return [], []
    try:
        wb = load_workbook(path, read_only=True)
        rows = list(wb.active.iter_rows(values_only=True))
        wb.close()
    except Exception as error:
        print(f"Could not read the previous {path.name} ({error}). Its listings will be scraped again.")
        return [], []
    if not rows:
        return [], []
    headers = [str(header or "") for header in rows[0]]
    return headers, [{header: value for header, value in zip(headers, values) if header and value not in (None, "")}
                     for values in rows[1:]]


def load_previous(jobs):
    index = {(sku, url): i for i, (sku, url) in enumerate(jobs)}
    done, spec_names = {}, []
    for path in [OUTPUT_FILE, OUTPUT_FILE.with_name(DUP_FILE)] + [OUTPUT_FILE.with_name(name) for name in SIDE_FILES.values()]:
        headers, rows = read_rows(path)
        if path == OUTPUT_FILE:
            spec_names = [header for header in headers if header and header not in FIXED_COLS and header not in TAIL_COLS]
        for row in rows:
            key = (str(row.get("SKU", "")), str(row.get("Link", "")))
            i = index.get(key)
            if i is None:
                continue
            if str(row.get("Status", "")).startswith("Error"):
                continue
            done[i] = [row]
    return done, spec_names


def duplicate_rows(jobs):
    """Later rows that open the same product (same ASIN, even with a different tracking link)."""
    first, dup = {}, {}
    for i, (sku, url) in enumerate(jobs):
        key = master_store.link_key(url) or (str(sku), str(url))
        if key in first:
            dup[i] = first[key]
        else:
            first[key] = i
    return dup


def scrape_listing(ctx, page, sku, url, spec_names):
    data, specs = scrape(page, url)
    if not data.get("Title") or data.get("_skip"):
        mark = data.get("_skip") or "listing ended"
        print(f"  Skipped: {mark}")
        return [{"SKU": sku, "Link": url, "Title": mark}]
    row = {"SKU": sku, "Link": url, "Status": "OK"}
    row.update(data)
    row.update(specs)
    urls = [item for item in data.get("Image Links", "").split("\n") if item]
    if urls:
        saved, folder = download_images(ctx.request, sku or data["Item Number"], urls)
        row["Images Downloaded"] = f"{saved}/{len(urls)}"
        row["Images Folder"] = str(folder)
        row["Image Count"] = len(urls)
    for key in specs:
        if key not in spec_names:
            spec_names.append(key)
    return [row]


def main():
    if not INPUT_FILE.exists():
        make_template()
        return 0
    jobs = read_input()
    if not jobs:
        print("No links were found in the input file.")
        return 0
    done_rows, spec_names = load_previous(jobs)
    dup = duplicate_rows(jobs)
    for i, first in dup.items():
        sku, url = jobs[i]
        same = jobs[first][0]
        print(f"Excel row {i + 2} ({sku}) is the same product as {same}. Counted once.")
        done_rows[i] = [{"SKU": sku, "Link": url, "Reason": "duplicate", "Same as SKU": same}]
    results_for = lambda: [row for i in sorted(done_rows) for row in done_rows[i]]
    if len(done_rows) == len(jobs):
        report(jobs, done_rows)
        write_output(results_for(), spec_names)
        print("Every listing in the input file is already scraped. Nothing to do.")
        return 0

    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as playwright:
        ctx = playwright.chromium.launch_persistent_context(
            str(PROFILE_DIR), channel="chrome", headless=False,
            viewport={"width": 1400, "height": 900}, locale="en-AU",
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        for n, (sku, url) in enumerate(jobs, 1):
            if n - 1 in done_rows:
                continue
            if not re.match(r"https?://\S+$", url.strip(), re.I) or "amazon." not in url.lower():
                print(f"[{n}/{len(jobs)}] {sku}  Skipped: no valid Amazon link")
                done_rows[n - 1] = [{"SKU": sku, "Link": url, "Title": NO_LINK}]
                write_output(results_for(), spec_names)
                report(jobs, done_rows, sku)
                continue
            report(jobs, done_rows, sku)
            print(f"[{n}/{len(jobs)}] {sku}  {url}")
            failures = 0
            while True:
                wait_for_internet()
                try:
                    rows = scrape_listing(ctx, page, sku, url, spec_names)
                except Exception as error:
                    if browser_closed(error, page):
                        stop_run(f"The browser window was closed while scraping {sku}.")
                    if not internet_ok():
                        print(f"  Network problem: {first_line(error)}")
                        continue
                    failures += 1
                    print(f"  Error: {first_line(error)}")
                    if failures >= MAX_ATTEMPTS:
                        stop_run(f"Stopped at {sku} after {MAX_ATTEMPTS} failed attempts. Last error: {first_line(error)}")
                    print(f"  Retrying {sku} (attempt {failures + 1} of {MAX_ATTEMPTS})...")
                    time.sleep(random.uniform(3, 5))
                    continue
                break
            done_rows[n - 1] = rows
            write_output(results_for(), spec_names)
            report(jobs, done_rows, sku)
        ctx.close()
    counts = kind_counts(done_rows)
    report(jobs, done_rows)
    print(f"\nFinished. Complete: {counts['Complete']} ({OUTPUT_FILE.name}) | "
          f"Duplicates: {counts['Duplicates']} ({DUP_FILE}) | "
          f"Variations: {counts['Variations']} ({SIDE_FILES['variations']}) | "
          f"Ended: {counts['Ended']} ({SIDE_FILES['ended']})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
