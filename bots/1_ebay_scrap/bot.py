"""eBay listing scraper.

Reads input.xlsx (columns: SKU, Link), opens every listing, collects everything it
can find (title, price, item specifics, full description text, description tables,
images ...) and writes output.xlsx with one row per SKU.
"""
import json
import os
import random
import re
import shutil
import socket
import sys
import time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

BASE = Path(__file__).parent
sys.path.insert(0, str(BASE.parent.parent))
import master_store  # noqa: E402

INPUT_FILE = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "input.xlsx"
OUTPUT_FILE = Path(os.environ.get("BOT_OUTPUT_FILE") or BASE / "output.xlsx")
PROFILE_DIR = Path(__file__).resolve().parents[2] / "browser_profiles" / "ebay"
IMAGES_DIR = Path(os.environ.get("BOT_IMAGES_DIR") or BASE / "images")
RUN_STAMP = time.strftime("%H%M%S")
SLOWNESS = 1.0  # multiplies every human-like pause; raise (e.g. 1.5 or 2) to go slower

FIXED_COLS = [
    "SKU", "Link", "Status", "Item Number", "Variation ID", "Variation Stock", "Variation Note",
    "Title", "Price", "Shipping",
    "Seller", "Condition", "Category", "Image Count", "Images Downloaded",
    "Images Folder", "Image Links",
]
# specifics already stored in a fixed column are not repeated as dynamic columns
SKIP_SPECIFICS = {"Condition", "Category"}
SECTION_HEADINGS = {
    "Features": r"features?",
    "Specification": r"specifications?|specs?",
    "Package Included": r"package (?:included|includes|contents?|list)|what'?s in the box|in the box",
    "Note": r"notes?",
}
TAIL_COLS = [
    "Description Features", "Description Specification", "Description Package Included",
    "Description Note", "Description Tables", "Description Full Text",
]
DESC_COLS = TAIL_COLS


MAX_ATTEMPTS = 3  # tries per listing for errors that are not caused by the internet connection
STOP_EXIT_CODE = 4


def progress(done, total, item="", counts=None, last="", next_=""):
    """Machine-readable line for the dashboard."""
    print("@@PROGRESS " + json.dumps({"done": done, "total": total, "item": item, "counts": counts,
                                      "last": last, "next": next_}), flush=True)


def resume_point(jobs, done_rows):
    """(last complete listing, next listing to scrape) as text, e.g. '#15 ABC-1 (Excel row 16)'."""
    nxt = next((i for i in range(len(jobs)) if i not in done_rows), None)
    last = (len(jobs) if nxt is None else nxt) - 1
    label = lambda i: f"#{i + 1} {jobs[i][0]} (Excel row {i + 2})"
    return (label(last) if last >= 0 else ""), (label(nxt) if nxt is not None else "")


def report(jobs, done_rows, item=""):
    last, nxt = resume_point(jobs, done_rows)
    progress(len(done_rows), len(jobs), item, kind_counts(done_rows), last, nxt)


def status(state, message=""):
    print("@@STATUS " + json.dumps({"state": state, "until": None, "message": message}), flush=True)


def internet_ok():
    for host, port in (("www.ebay.com.au", 443), ("8.8.8.8", 53), ("1.1.1.1", 443)):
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
    print("  The internet connection is down. The bot is paused and continues when it is back...")
    status("offline", "No internet connection. The bot is paused and continues automatically "
                      "from the last completed listing when the connection is back.")
    while not internet_ok():
        time.sleep(5)
    print("  The internet connection is back. Continuing.")
    status("running")


def browser_closed(error, page):
    text = str(error).lower()
    return (page.is_closed() or type(error).__name__ == "TargetClosedError"
            or "has been closed" in text or "target closed" in text or "browser has disconnected" in text)


def first_line(error):
    return (str(error).strip().splitlines() or [type(error).__name__])[0][:300]


def stop_run(reason):
    """Stop the whole run; nothing of the current listing is saved, so Resume starts with it."""
    print(f"STOPPED: {reason}")
    status("stopped", reason)
    raise SystemExit(STOP_EXIT_CODE)


def make_template():
    wb = Workbook()
    ws = wb.active
    ws.append(["SKU", "Link"])
    ws.append(["SKU-001", "https://www.ebay.com.au/itm/175428760848"])
    wb.save(INPUT_FILE)
    print(f"{INPUT_FILE.name} was not found, so a template was created. Fill in SKU and Link, then run the bot again.")


def read_input():
    ws = load_workbook(INPUT_FILE, read_only=True).active
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0 or not row:
            continue
        if not row[1]:
            continue
        rows.append((str(row[0] or "").strip(), str(row[1]).strip()))
    return rows


def item_number(url):
    m = re.search(r"/itm/(?:[^/?]*/)?(\d{9,14})", url)
    return m.group(1) if m else ""


def wait_if_blocked(page):
    """eBay sometimes shows a human check. Let the user solve it in the open window."""
    for _ in range(200):
        title = (page.title() or "").lower()
        if "pardon" not in title and "robot" not in title and "captcha" not in title:
            return
        if _ == 0:
            print("  eBay is asking for verification. Solve it in the browser window; the bot is waiting...")
        time.sleep(3)


def human_pause(low, high):
    time.sleep(random.uniform(low, high) * SLOWNESS)


def human_scroll(page, max_steps=7):
    """Scroll down like a person: uneven steps, pauses, small scroll-backs, mouse drifting."""
    x, y = random.randint(300, 900), random.randint(200, 500)
    page.mouse.move(x, y)
    for _ in range(max_steps):
        page.mouse.move(x + random.randint(-80, 80), y + random.randint(-60, 60), steps=random.randint(5, 15))
        page.mouse.wheel(0, random.randint(500, 900))
        human_pause(0.3, 0.7)
        if random.random() < 0.1:  # occasionally glance back up
            page.mouse.wheel(0, -random.randint(100, 300))
            human_pause(0.2, 0.5)
        if random.random() < 0.05:  # occasionally stop and read
            human_pause(0.8, 1.5)
        at_bottom = page.evaluate("window.innerHeight + window.scrollY >= document.body.scrollHeight - 50")
        if at_bottom:
            break


def safe_text(page, selector):
    try:
        loc = page.locator(selector).first
        if loc.count():
            return re.sub(r"\s+", " ", loc.inner_text(timeout=2000)).strip()
    except Exception:
        pass
    return ""


def get_specifics(page):
    try:
        page.locator("text=Read more").first.click(timeout=1500)
    except Exception:
        pass
    return page.evaluate(
        """() => {
            const out = [];
            const root = document.querySelector('.x-about-this-item') || document;
            root.querySelectorAll('dt.ux-labels-values__labels').forEach(l => {
                const v = l.parentElement.querySelector('dd.ux-labels-values__values');
                if (v) out.push([l.innerText.trim(), v.innerText.replace(/\\s*\\n\\s*/g, ' ').replace(/\\s*See all condition definitions\\s*$/i, '').trim()]);
            });
            return out;
        }"""
    )


def get_images(page):
    urls = page.evaluate(
        """() => [...document.querySelectorAll('.ux-image-carousel-item img, .ux-image-grid img')]
            .map(i => i.getAttribute('data-zoom-src') || i.getAttribute('data-src') || i.src).filter(Boolean)"""
    )
    seen, out = set(), []
    for u in urls:
        u = re.sub(r"s-l\d+", "s-l1600", u)
        if u not in seen:
            seen.add(u)
            out.append(u)
    return out


def get_videos(page):
    """mp4 links of the listing's videos (video tags plus links embedded in the page data)."""
    html = page.content().replace("\\u002F", "/").replace("\\/", "/")
    urls = page.evaluate(
        "() => [...document.querySelectorAll('video, video source')].map(v => v.currentSrc || v.src).filter(Boolean)"
    )
    urls += re.findall(r"https?://[^\"'\s<>\\]+?\.mp4[^\"'\s<>\\]*", html)
    seen, out = set(), []
    for u in urls:
        key = u.split("?")[0]
        if u.startswith("http") and ".mp4" in key.lower() and key not in seen:
            seen.add(key)
            out.append(u)
    return out


DESC_TABLES_JS = """() => [...document.querySelectorAll('table')].map(t =>
    [...t.querySelectorAll('tr')].map(r =>
        [...r.children].map(c => c.innerText.trim()).filter(Boolean).join(': ')
    ).filter(Boolean).join('\\n')
).filter(Boolean)"""


def read_description(frame):
    # the frame body can report as hidden, so read it with evaluate instead of locators
    text = frame.evaluate("document.body ? document.body.innerText : ''")
    return text.strip(), "\n\n".join(frame.evaluate(DESC_TABLES_JS))


def get_description(page, url):
    """Return (full_text, tables_text) from the seller's description iframe.

    eBay adds the iframe late on some pages, so scroll and wait for it; if it is still missing or empty,
    read the same description from eBay's description page directly.
    """
    text, tables = "", ""
    try:
        iframe = page.locator("#desc_ifr")
        for _ in range(10):
            if iframe.count():
                break
            page.mouse.wheel(0, 1500)
            page.wait_for_timeout(1000)
        if iframe.count():
            iframe.scroll_into_view_if_needed(timeout=60000)
            page.wait_for_timeout(700)
            frame = iframe.element_handle().content_frame()
            frame.wait_for_load_state("domcontentloaded", timeout=180000)
            page.wait_for_timeout(700)
            text, tables = read_description(frame)
    except Exception as e:
        print(f"  Description frame could not be read ({first_line(e)}), trying eBay's description page")
    item = item_number(url)
    if text or not item:
        return text, tables
    desc = page.context.new_page()
    try:
        desc.goto(f"https://itm.ebaydesc.com/itmdesc/{item}", timeout=120000)
        desc.wait_for_load_state("domcontentloaded", timeout=120000)
        text, tables = read_description(desc)
        text = re.sub(r"^\s*eBay\s*\n", "", text)
        print("  Description read from eBay's description page" if text else "  This listing has no description")
    except Exception as e:
        print(f"  Description not found: {first_line(e)}")
    finally:
        desc.close()
    return text, tables


def get_variations(page):
    """One dict per variation (id, options, price, stock) read from the page's MSKU JSON."""
    html = page.content()
    i = html.find('"MSKU":{"_type":"VariationViewModel"')
    if i < 0:
        return []
    try:
        msku, _ = json.JSONDecoder().raw_decode(html[i + len('"MSKU":'):])
    except ValueError:
        return []
    items = msku.get("menuItemMap", {})
    out = []
    for vid, v in sorted(msku.get("variationsMap", {}).items()):
        options = {}
        for menu in msku.get("selectMenus", []):
            for value_id in menu.get("menuItemValueIds", []):
                item = items.get(str(value_id), {})
                if int(vid) in item.get("matchingVariationIds", []):
                    options[menu.get("displayLabel", "Option")] = item.get("valueName", "")
        price = (v.get("binModel", {}).get("price", {}).get("textSpans") or [{}])[0].get("text", "")
        qty = v.get("quantity", {})
        stock = "Out of stock" if qty.get("outOfStock") else (
            (qty.get("availabilitySignal", {}).get("textSpans") or [{}])[0].get("text", ""))
        out.append({"id": vid, "options": options, "price": price, "stock": stock})
    return out


def variation_note(variations, spec_map):
    """Item specifics are listing-wide, so they can disagree with a variation (e.g. size)."""
    risky = [k for k in spec_map if re.search(r"length|width|height|size|dimension|colou?r|weight", k, re.I)]
    if not risky:
        return ""
    return "Specifics are same for all variations, verify: " + ", ".join(risky)


def split_sections(text):
    """Cut description text into Features / Specification / Package Included / Note."""
    heading_re = {
        name: re.compile(rf"^\s*(?:{pat})\s*:?\s*$", re.I) for name, pat in SECTION_HEADINGS.items()
    }
    sections, current = {}, None
    for line in text.splitlines():
        line = line.rstrip()
        hit = next((n for n, rx in heading_re.items() if rx.match(line)), None)
        if hit:
            current = hit
            sections.setdefault(current, [])
        elif current and line.strip():
            sections[current].append(line.strip())
    return {k: "\n".join(v) for k, v in sections.items()}


def clean_url(url):
    """Drop tracking params (itmmeta, hash ...); they can trigger eBay's error page."""
    m = re.match(r"(https?://[^/]+)/itm/(?:[^/?]*/)?(\d{9,14})", url)
    if not m:
        return url
    var = re.search(r"[?&]var=(\d+)", url)  # variation listings show an error page without it
    return f"{m.group(1)}/itm/{m.group(2)}" + (f"?var={var.group(1)}" if var else "")


def scrape(page, url):
    page.goto(url, wait_until="domcontentloaded", timeout=0)  # 0 = no limit, slow net is fine
    wait_if_blocked(page)
    if "error" in (page.title() or "").lower():  # tracking params can trigger eBay's error page
        page.goto(clean_url(url), wait_until="domcontentloaded", timeout=0)
        wait_if_blocked(page)
        if "error" in (page.title() or "").lower():  # eBay error page (flaky): let the caller retry
            return {"Title": ""}, {}
    try:
        page.wait_for_selector("h1", state="attached", timeout=180000)  # ended pages have a hidden h1
    except PWTimeout:
        pass
    # ended listing: "ENDED" badge on the photo (.x-photos-cvip) / as its own text line, no buy button
    if page.evaluate(
        r"""() => /ended/i.test(document.querySelector('.x-photos-cvip')?.innerText || '')
            || /^\s*ended\s*$|this listing (has |was )?ended|bidding has ended/im.test(document.body.innerText)"""
    ):
        return {"Title": "", "_skip": "listing ended"}, {}
    if get_variations(page):  # variation listings are not scraped
        return {"Title": "", "_skip": "variations listing"}, {}
    human_pause(0.5, 1.0)  # "read" the top of the page first
    human_scroll(page)  # scroll through the page so lazy sections render

    data = {
        "Item Number": item_number(page.url) or item_number(url),
        "Title": safe_text(page, "h1.x-item-title__mainTitle, h1"),
        "Price": safe_text(page, ".x-price-primary__price") or safe_text(page, ".x-price-primary"),
        "Shipping": safe_text(page, ".ux-labels-values--shipping .ux-labels-values__values"),
        "Seller": safe_text(page, ".x-sellercard-atf__info__about-seller"),
    }
    specifics = get_specifics(page)
    spec_map = {}
    for label, value in specifics:
        spec_map[label] = value
    data["Condition"] = spec_map.get("Condition", "")
    data["Category"] = spec_map.get("Category", "") or page.evaluate(
        """() => {
            const items = [...document.querySelectorAll('.x-breadcrumb li')].map(e => e.innerText.trim()).filter(Boolean);
            return [...new Set(items)].join(' > ');
        }"""
    )

    images = get_images(page)
    data["Image Count"] = len(images)
    data["Image Links"] = "\n".join(images)

    full_text, tables = get_description(page, url)
    for name, body in split_sections(full_text).items():
        data[f"Description {name}"] = body
    data["Description Tables"] = tables
    data["Description Full Text"] = full_text
    data["_videos"] = get_videos(page)
    data["_variations"] = get_variations(page)
    data["_variation_note"] = variation_note(data["_variations"], spec_map)
    return data, {k: v for k, v in spec_map.items() if k not in SKIP_SPECIFICS}


def safe_name(name):
    name = re.sub(r"\s*\(TEST\)\s*$", "", name, flags=re.I)  # "CR-NH-0002(TEST)" -> "CR-NH-0002"
    return re.sub(r'[<>:"/\\|?*\s]+', "_", name).strip("._") or "NO_SKU"


def download_images(request, sku, urls):
    """Save every image into images/<SKU>/<SKU>-1.ext, <SKU>-2.ext ... Returns (saved, folder)."""
    folder = IMAGES_DIR / safe_name(sku)
    folder.mkdir(parents=True, exist_ok=True)
    saved = 0
    for i, url in enumerate(urls, 1):
        ext = Path(url.split("?")[0]).suffix.lower() or ".jpg"
        target = folder / f"{safe_name(sku)}-{i}{ext}"
        if target.exists() and target.stat().st_size > 0:  # already downloaded on an earlier run
            saved += 1
            continue
        try:
            resp = request.get(url, timeout=180000)
            if resp.ok:
                target.write_bytes(resp.body())
                saved += 1
            else:
                print(f"  Image {i} failed to download (HTTP {resp.status})")
        except Exception as e:
            print(f"  Image {i} failed to download: {e}")
    return saved, folder


def download_videos(request, sku, urls):
    """Save listing videos into the same images/<SKU>/ folder as <SKU>-video-1.mp4 ..."""
    folder = IMAGES_DIR / safe_name(sku)
    folder.mkdir(parents=True, exist_ok=True)
    saved = 0
    for i, url in enumerate(urls, 1):
        target = folder / f"{safe_name(sku)}-video-{i}.mp4"
        if target.exists() and target.stat().st_size > 0:
            saved += 1
            continue
        try:
            resp = request.get(url, timeout=600000)
            if resp.ok:
                target.write_bytes(resp.body())
                saved += 1
            else:
                print(f"  Video {i} failed to download (HTTP {resp.status})")
        except Exception as e:
            print(f"  Video {i} failed to download: {e}")
    return saved


SIDE_FILES = {"variations": "variations_listings.xlsx", "ended": "ended_listings.xlsx"}
SIDE_COLS = ["SKU", "Link", "Reason"]
DUP_FILE = "duplicates.xlsx"
DUP_COLS = ["SKU", "Link", "Same as SKU"]
KIND_LABEL = {"complete": "Complete", "variations": "Variations", "ended": "Ended", "duplicate": "Duplicates"}
NO_LINK = "No valid eBay link in the input file"  # listed with the ended listings


def row_kind(row):
    """complete / variations / ended / duplicate: decides which output file a row goes to."""
    title = str(row.get("Title", "")).strip().lower()
    status = str(row.get("Status", "")).strip().lower()
    reason = str(row.get("Reason", "")).strip().lower()
    if reason == "duplicate":
        return "duplicate"
    if row.get("Variation ID") or "variation" in reason or "variations listing" in (title, status):
        return "variations"
    if status != "ok":  # "listing ended" marker, or the listing was removed / blocked
        return "ended"
    return "complete"


def kind_counts(done_rows):
    counts = {label: 0 for label in KIND_LABEL.values()}
    for rows in done_rows.values():
        if rows:  # duplicate input rows are done but have no rows of their own
            counts[KIND_LABEL[row_kind(rows[0])]] += 1
    return counts


def duplicate_rows(jobs):
    """Later rows that open the same product, even when the tracking text in the link differs."""
    first, dup = {}, {}
    for i, (sku, url) in enumerate(jobs):
        key = master_store.link_key(url) or (str(sku), str(url))
        if key in first:
            dup[i] = first[key]
        else:
            first[key] = i
    return dup


def check_duplicates(jobs, results):
    """Final check of the three output files: every listing saved once."""
    seen = {}
    for r in results:
        if r.get("Variation ID"):
            continue
        key = (str(r.get("SKU", "")), str(r.get("Link", "")))
        seen[key] = seen.get(key, 0) + 1
    twice = [s for (s, _), n in seen.items() if n > 1]
    if twice:
        print(f"Duplicate check: WARNING - saved more than once: {', '.join(twice)}")
    else:
        print("Duplicate check: OK - every listing is saved once in output.xlsx, "
              f"{SIDE_FILES['variations']} and {SIDE_FILES['ended']}.")

    variation_links = {str(r.get("Link", "")) for r in results if row_kind(r) == "variations"}
    links, skus = {}, {}
    for sku, url in dict.fromkeys(jobs):
        if not re.match(r"https?://", url):
            continue
        skus.setdefault(sku, []).append(url)
        if url not in variation_links:
            links.setdefault(url, []).append(sku)
    for sku, urls in skus.items():
        if len(urls) > 1:
            print(f"Input note: SKU {sku} has {len(urls)} different eBay links "
                  f"({', '.join(urls)}). Both are saved; please check the input file.")
    for url, names in links.items():
        if len(names) > 1:
            print(f"Input note: the same eBay link is used for different SKUs: "
                  f"{', '.join(names)} ({url}). Please check the input file.")


def save_sheet(path, title, headers, rows, wide=()):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for r in rows:
        ws.append([str(r.get(h, "") or "")[:32000] for h in headers])
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = 60 if h in wide else 22
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "C2"
    try:
        wb.save(path)
    except PermissionError:
        # the file is open in Excel: keep the data in a side file instead of crashing
        alt = path.with_name(f"{path.stem}_{RUN_STAMP}.xlsx")  # one side file per run, overwritten
        wb.save(alt)
        print(f"  {path.name} is open in Excel, so the data was saved to {alt.name} instead (please close Excel)")


def write_output(results, spec_names):
    """output.xlsx = complete products only; variation and ended listings get their own files."""
    groups = {kind: [] for kind in KIND_LABEL}
    for r in results:
        groups[row_kind(r)].append(r)
    save_sheet(OUTPUT_FILE, "Products", FIXED_COLS + spec_names + TAIL_COLS, groups["complete"],
               wide=TAIL_COLS + ["Image Links", "Title"])
    save_sheet(OUTPUT_FILE.with_name(DUP_FILE), "Duplicates", DUP_COLS, groups["duplicate"])
    for kind, name in SIDE_FILES.items():
        rows = [{"SKU": r.get("SKU", ""), "Link": r.get("Link", ""),
                 "Reason": r.get("Reason") or r.get("Title") or r.get("Status") or ""} for r in groups[kind]
                if not r.get("Variation ID")]  # one line per listing, not per variation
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
    except Exception as e:
        print(f"Could not read the previous {path.name} ({e}). Its listings will be scraped again.")
        return [], []
    if not rows:
        return [], []
    headers = [str(h or "") for h in rows[0]]
    return headers, [{h: v for h, v in zip(headers, values) if h and v not in (None, "")} for values in rows[1:]]


def load_previous(jobs):
    """Listings already saved in the three output files, grouped by input row, so a stopped run can resume.

    Returns ({input index: [rows]}, spec column names). Listings whose row ended in an error are left out,
    so they are scraped again.
    """
    index = {}
    for i, key in enumerate(jobs):
        index.setdefault(key, i)
    done, spec_names = {}, []
    for path in [OUTPUT_FILE, OUTPUT_FILE.with_name(DUP_FILE)] + [OUTPUT_FILE.with_name(n) for n in SIDE_FILES.values()]:
        headers, rows = read_rows(path)
        if path == OUTPUT_FILE:
            spec_names = [h for h in headers if h and h not in FIXED_COLS and h not in TAIL_COLS]
        orphans, last = 0, None
        for row in rows:
            sku, link = str(row.get("SKU", "")), str(row.get("Link", ""))
            i = index.get((sku, link))
            if i is None and last is not None and link == jobs[last][1]:
                i = last  # variation rows (SKU-1, SKU-2 ...) belong to the listing above them
            if i is None:
                orphans += 1
                continue
            same = lambda r: (r.get("SKU"), r.get("Link"), r.get("Variation ID")) == \
                (row.get("SKU"), row.get("Link"), row.get("Variation ID"))
            if not any(same(r) for r in done.get(i, [])):  # a listing saved twice is kept once
                done.setdefault(i, []).append(row)
            last = i
        if orphans:
            backup = path.with_name(f"{path.stem}_before_resume_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
            shutil.copy2(path, backup)
            print(f"{orphans} rows in {path.name} do not match the current input file. "
                  f"A copy of the old file was saved as {backup.name}.")
    for i in [i for i, rs in done.items() if any(str(r.get("Status", "")).startswith("Error") for r in rs)]:
        del done[i]
    no_desc = [i for i, rs in done.items()
               if row_kind(rs[0]) == "complete" and not any(r.get(c) for r in rs for c in DESC_COLS)]
    if no_desc:
        print(f"{len(no_desc)} saved products have no description "
              f"({', '.join(jobs[i][0] for i in no_desc[:10])}{', ...' if len(no_desc) > 10 else ''}). "
              f"They will be scraped again.")
        for i in no_desc:
            del done[i]
    return done, spec_names


def main():
    if not INPUT_FILE.exists():
        make_template()
        return
    jobs = read_input()
    if not jobs:
        print("No links were found in the input file.")
        return

    done_rows, spec_names = load_previous(jobs)
    dup = duplicate_rows(jobs)
    for i, first in dup.items():
        sku, url = jobs[i]
        same = jobs[first][0]
        print(f"Excel row {i + 2} ({sku}) is the same product as {same}. Counted once.")
        done_rows[i] = [{"SKU": sku, "Link": url, "Reason": "duplicate", "Same as SKU": same}]
    results_for = lambda: [r for i in sorted(done_rows) for r in done_rows[i]]
    if done_rows:
        last, nxt = resume_point(jobs, done_rows)
        print(f"Resuming: {len(done_rows)} of {len(jobs)} listings are already saved and will be skipped.")
        if nxt:
            print(f"Last completely scraped listing: {last or 'none'}. Continuing from {nxt}.")
    if len(done_rows) == len(jobs):
        report(jobs, done_rows)
        write_output(results_for(), spec_names)  # rewrites the files without listings that were saved twice
        print("Every listing in the input file is already scraped. Nothing to do.")
        check_duplicates(jobs, results_for())
        return

    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE_DIR), channel="chrome", headless=False,
            viewport={"width": 1400, "height": 900}, locale="en-AU",
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        scraped = 0
        for n, (sku, url) in enumerate(jobs, 1):
            if n - 1 in done_rows:
                continue
            if not re.match(r"https?://\S+$", str(url).strip(), re.I):  # e.g. a note typed in the link column
                print(f"[{n}/{len(jobs)}] {sku}  Skipped: no valid eBay link in the input file ({str(url)[:80]!r})")
                done_rows[n - 1] = [{"SKU": sku, "Link": url, "Title": NO_LINK}]
                write_output(results_for(), spec_names)
                report(jobs, done_rows, sku)
                continue
            if scraped:
                human_pause(1.5, 3)  # gap between listings
                if scraped % 8 == 0:  # longer break every few listings
                    print("  Taking a short break...")
                    human_pause(4, 6)
            scraped += 1
            report(jobs, done_rows, sku)
            print(f"[{n}/{len(jobs)}] {sku}  {url}")
            failures = 0
            while True:
                wait_for_internet()
                try:
                    rows = scrape_listing(ctx, page, sku, url, spec_names)
                except Exception as e:
                    if browser_closed(e, page):
                        stop_run(f"The browser window was closed while scraping {sku}.")
                    if not internet_ok():
                        print(f"  Network problem: {first_line(e)}")
                        continue  # waits for the connection, then scrapes this listing again
                    failures += 1
                    print(f"  Error: {first_line(e)}")
                    if failures >= MAX_ATTEMPTS:
                        stop_run(f"Stopped at {sku} after {MAX_ATTEMPTS} failed attempts. Last error: {first_line(e)}")
                    print(f"  Retrying {sku} (attempt {failures + 1} of {MAX_ATTEMPTS})...")
                    human_pause(4, 6)
                    continue
                if page.is_closed():
                    stop_run(f"The browser window was closed while scraping {sku}.")
                if not internet_ok():  # data loaded during an outage may be incomplete
                    print("  The internet connection dropped while this listing was loading. It will be scraped again.")
                    continue
                break
            done_rows[n - 1] = rows
            write_output(results_for(), spec_names)  # only fully scraped listings are saved
            report(jobs, done_rows, sku)
        ctx.close()
    counts = kind_counts(done_rows)
    report(jobs, done_rows)
    print(f"\nFinished. Complete: {counts['Complete']} ({OUTPUT_FILE.name}) | "
          f"Duplicates: {counts['Duplicates']} ({DUP_FILE}) | "
          f"Variations: {counts['Variations']} ({SIDE_FILES['variations']}) | "
          f"Ended: {counts['Ended']} ({SIDE_FILES['ended']})")
    check_duplicates(jobs, results_for())


def scrape_listing(ctx, page, sku, url, spec_names):
    """Scrape one listing and download its images. Returns its output rows; raises on any error."""
    row = {"SKU": sku, "Link": url}
    data, specs = scrape(page, url)
    for _ in range(3):  # eBay's error page is flaky: retry before calling it ended
        if data["Title"] or data.get("_skip"):
            break
        print(f"  Title not found (page: {page.title()!r}), retrying...")
        wait_if_blocked(page)
        page.wait_for_timeout(5000)
        data, specs = scrape(page, url)
    if not data["Title"] or data.get("_skip"):  # ended / removed / variations: only mark it
        mark = data.get("_skip") or "listing ended"
        print(f"  Skipped: {mark}")
        return [{"SKU": sku, "Link": url, "Title": mark}]
    variations = data.pop("_variations", [])
    var_note = data.pop("_variation_note", "")
    videos = data.pop("_videos", [])
    row.update(data)
    row.update(specs)
    urls = [u for u in data.get("Image Links", "").split("\n") if u]
    if urls:
        saved, folder = download_images(ctx.request, sku or data["Item Number"], urls)
        if saved < len(urls):  # a short outage: already saved images are skipped on the second pass
            wait_for_internet()
            saved, folder = download_images(ctx.request, sku or data["Item Number"], urls)
        row["Images Downloaded"] = f"{saved}/{len(urls)}"
        row["Images Folder"] = str(folder)
    if videos:
        got = download_videos(ctx.request, sku or data["Item Number"], videos)
        print(f"  Videos downloaded: {got}/{len(videos)}")
    for k in specs:
        if k not in spec_names:
            spec_names.append(k)
    row["Status"] = "OK" if data["Title"] else "Title not found (listing removed or blocked)"
    if not variations:
        return [row]
    print(f"  Found {len(variations)} variations")
    rows = [{"SKU": sku, "Link": url, "Status": "Variations listing"}]  # marker row, rest blank
    for vn, var in enumerate(variations, 1):
        vrow = dict(row)
        vrow["SKU"] = f"{sku}-{vn}"
        vrow["Variation ID"] = var["id"]
        vrow["Price"] = var["price"] or row.get("Price", "")
        vrow["Variation Stock"] = var["stock"]
        vrow["Variation Note"] = var_note
        for label, value in var["options"].items():
            col = f"Variation {label}"
            vrow[col] = value
            if col not in spec_names:
                spec_names.append(col)
        rows.append(vrow)
    return rows


if __name__ == "__main__":
    sys.exit(main())

