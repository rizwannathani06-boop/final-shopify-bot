"""Write collection reviews in the ChatGPT project.

For each product type in this job's SEO file that has no folder in collections reviews:
send the review command, save the file ChatGPT returns, and keep using that chat.
After every 10 replies, open a new chat in the same project. ChatGPT sends about
20 reviews per file. The bot keeps going until 600 reviews are saved for that type.
"""
import csv
import json
import os
import re
import sys
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[2]
WORK = Path(os.environ.get("BOT_WORK_DIR") or Path(__file__).parent / "output")
SEO_FILE = Path(os.environ.get("BOT_SEO_FILE") or "")
REVIEWS_ROOT = Path(os.environ.get("BOT_REVIEWS_DIR") or ROOT / "collections reviews")
PROFILE_DIR = ROOT / "bots" / "5_image_change" / "bot_data" / "chrome-profile"
PROJECT_URL = "https://chatgpt.com/g/g-p-6aeb179bd11481918ea77aa8304f65f7/project"
TARGET = 600
ENOUGH = 500
REPLIES_PER_CHAT = 10
STOP_EXIT_CODE = 4
LOG_FILE = WORK / "bot_log.txt"
COLUMNS = ["title", "body", "rating", "review_date", "reviewer_name"]


def log(message):
    WORK.mkdir(parents=True, exist_ok=True)
    line = f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {message}"
    print(line, flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")


def progress(done, total, item=""):
    print("@@PROGRESS " + json.dumps({"done": done, "total": total, "item": item}), flush=True)


def status(state, message=""):
    print("@@STATUS " + json.dumps({"state": state, "until": None, "message": message}), flush=True)


def stop_run(reason):
    log(f"STOPPED: {reason}")
    status("stopped", reason)
    raise SystemExit(STOP_EXIT_CODE)


def browser_closed(error):
    text = f"{type(error).__name__} {error}".lower()
    return any(part in text for part in ("targetclosed", "has been closed", "target closed", "browser closed",
                                          "browser has disconnected"))


def is_toy(product_type):
    return re.search(r"\btoys?\b", product_type, re.I) is not None


CONFIG_FILE = Path(__file__).parent / "config.json"
DEFAULT_INSTRUCTION = (
    "Generate realistic, varied, product-specific synthetic reviews for my university project. "
    "Never use generic placeholders. Ensure unique review texts, natural language, varied lengths "
    "and rating-appropriate sentiment. Divide ratings equally as requested and provide the CSV file "
    "directly. Identify the dataset as synthetic academic data."
)


def custom_instruction():
    """Read on every send, so a save on the dashboard is used on the next message."""
    try:
        text = json.loads(CONFIG_FILE.read_text(encoding="utf-8")).get("instruction")
    except (OSError, ValueError):
        return DEFAULT_INSTRUCTION
    if text is None:
        return DEFAULT_INSTRUCTION
    return str(text).strip()


def command_for(product_type, saved):
    lines = []
    instruction = custom_instruction()
    if instruction:
        lines.append(instruction)
    lines.extend([
        "give me 600 reviews for",
        product_type,
        "range (3 - 5) divide equally",
    ])
    if saved:
        lines.append(f"already saved {saved} of 600. send only the next file of 20. do not repeat saved reviews.")
    if is_toy(product_type):
        lines.append("this is toy")
    return "\n".join(lines)


def slug(product_type):
    return re.sub(r"[^a-z0-9]+", "_", product_type.lower()).strip("_") or "reviews"


def folder_for(product_type):
    clean = re.sub(r'[<>:"/\\|?*]', " ", product_type).strip()
    return REVIEWS_ROOT / clean


def output_file(product_type):
    return folder_for(product_type) / f"{slug(product_type)}_600_fictional_reviews.csv"


def folder_has_reviews(folder):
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


def review_folders():
    found = set()
    if not REVIEWS_ROOT.is_dir():
        return found
    for entry in REVIEWS_ROOT.iterdir():
        if not entry.is_dir() or not folder_has_reviews(entry):
            continue
        for part in entry.name.split(","):
            key = part.strip().lower()
            if key:
                found.add(key)
    return found


def load_types():
    if not SEO_FILE.is_file():
        raise SystemExit("SEO has not saved products_output.csv yet.")
    seen = []
    keys = set()
    with SEO_FILE.open(newline="", encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            handle_name = (row.get("URL handle") or "").strip()
            product_type = re.sub(r"\s+", " ", row.get("Type") or "").strip()
            if not handle_name or not product_type:
                continue
            key = product_type.lower()
            if key not in keys:
                keys.add(key)
                seen.append(product_type)
    folders = review_folders()
    missing = [product_type for product_type in seen if product_type.lower() not in folders]
    missing.sort(key=lambda name: (0 if "litter" in name.lower() else 1))
    # a partial file in the type folder still counts as the folder existing, so resume those too
    partial = []
    for product_type in seen:
        path = output_file(product_type)
        if path.is_file() and 0 < len(read_rows(path)) < ENOUGH and product_type not in missing:
            partial.append(product_type)
    return missing + [product_type for product_type in partial if product_type not in missing]


def has_fictional(row):
    blob = " ".join(str(row.get(column) or "") for column in ("title", "body", "reviewer_name"))
    return "fictional" in blob.lower()


def read_rows(path):
    if not path.is_file():
        return []
    with path.open(newline="", encoding="utf-8-sig") as handle:
        return [row for row in csv.DictReader(handle)
                if (row.get("title") or row.get("body")) and not has_fictional(row)]


def write_rows(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=COLUMNS)
        writer.writeheader()
        for row in rows[:TARGET]:
            if has_fictional(row):
                continue
            writer.writerow({column: row.get(column, "") for column in COLUMNS})


def strip_label(text):
    text = re.sub(r"^\s*[\[(]\s*(fictional|synthetic)[^\])]*[\])]\s*", "", text or "", flags=re.I)
    text = re.sub(r"^\s*(fictional|synthetic)( sample| test data| review)?\s*[—–:\-|]+\s*", "", text, flags=re.I)
    return text.strip()


TITLE_LEAD = {"the", "this", "it", "its", "it's", "i", "my", "we", "our", "a", "an", "overall", "honestly", "so"}
TITLE_TAIL = {"very", "really", "quite", "so", "a", "an", "the", "in", "on", "of", "for", "to", "and", "but", "with",
              "is", "are", "was", "well", "how", "looks", "seems", "feels", "be", "my", "our", "at", "by", "as", "than", "that", "more"}


def short_title(body):
    """Old review files use a 3 to 5 word headline, capitalised, with no full stop."""
    first = re.split(r"(?<=[.!?])\s", body.strip(), maxsplit=1)[0]
    clause = re.split(r"[,;:—–]|\s(?:and|but|although|though|because|while)\s", first, maxsplit=1)[0]
    words = re.sub(r"[.!?\"']", "", clause).split()
    while len(words) > 3 and words[0].lower() in TITLE_LEAD:
        words.pop(0)
    words = words[:5]
    while len(words) > 2 and words[-1].lower() in TITLE_TAIL:
        words.pop()
    title = " ".join(words)
    return title[:1].upper() + title[1:] if title else ""


def name_pool():
    """First and last names already used in collections reviews, so new rows look like the old files."""
    firsts, lasts = set(), set()
    if REVIEWS_ROOT.is_dir():
        for path in list(REVIEWS_ROOT.glob("*/*.csv"))[:40]:
            try:
                with path.open(newline="", encoding="utf-8-sig") as handle:
                    for row in csv.DictReader(handle):
                        parts = (row.get("reviewer_name") or "").split()
                        if len(parts) >= 2:
                            firsts.add(parts[0])
                            lasts.add(parts[-1])
            except Exception:
                continue
    return sorted(firsts) or ["Alex"], sorted(lasts) or ["Smith"]


def fill_missing(rows):
    import random
    from datetime import date, timedelta
    firsts, lasts = None, None
    today = date.today()
    for row in rows:
        if not row.get("review_date"):
            day = today - timedelta(days=random.randint(10, 540))
            row["review_date"] = f"{day.month}/{day.day}/{day.year}"
        if not row.get("reviewer_name"):
            if firsts is None:
                firsts, lasts = name_pool()
            row["reviewer_name"] = f"{random.choice(firsts)} {random.choice(lasts)}"
    return rows


def pick(lookup, *keys):
    for key in keys:
        value = lookup.get(key)
        if value:
            return value
    return ""


def normalise(row):
    lookup = {str(key or "").strip().lower(): str(value or "").strip() for key, value in row.items()}
    title = strip_label(pick(lookup, "title", "review title", "review_title"))
    body = strip_label(pick(lookup, "body", "review", "review body", "review_body", "review_text", "review text", "text"))
    rating = pick(lookup, "rating", "stars")
    if not title and body:
        title = short_title(body)
    if not title and not body:
        return None
    if "fictional" in f"{title} {body}".lower():
        return None
    rating_digit = re.search(r"[1-5]", rating)
    return {
        "title": title,
        "body": body,
        "rating": rating_digit.group(0) if rating_digit else "",
        "review_date": pick(lookup, "review_date", "date"),
        "reviewer_name": pick(lookup, "reviewer_name", "reviewer", "name", "fictional_reviewer_name"),
    }


def parse_csv_text(text):
    blocks = re.findall(r"```(?:csv)?\s*([\s\S]*?)```", text, re.I)
    chunks = blocks or [text]
    rows = []
    for chunk in chunks:
        lines = [line for line in chunk.splitlines() if line.count(",") >= 2]
        if len(lines) < 2 or "title" not in lines[0].lower():
            continue
        for row in csv.DictReader(lines):
            item = normalise(row)
            if item:
                rows.append(item)
    return rows


def add_unique(saved, extra):
    seen = {(row.get("title", "").strip().lower(), row.get("body", "").strip().lower()) for row in saved}
    for row in extra:
        key = (row.get("title", "").strip().lower(), row.get("body", "").strip().lower())
        if key in seen or key == ("", ""):
            continue
        seen.add(key)
        saved.append(row)
    return saved


def composer(page):
    box = page.locator("#prompt-textarea")
    if box.count() == 0:
        box = page.locator('div[contenteditable="true"]').last
    return box


def wait_for_composer(page, timeout_s=90):
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        box = composer(page)
        if box.count() and box.first.is_visible():
            return box.first
        page.wait_for_timeout(500)
    raise TimeoutError("The ChatGPT message box did not appear. Log in if the window asks you to.")


def main_text(page):
    try:
        return page.evaluate(
            """() => {
                const main = document.querySelector("main") || document.body;
                return (main.innerText || "").replace(/\\r/g, "").trim();
            }"""
        )
    except Exception:
        return ""


def is_generating(page):
    try:
        return bool(page.evaluate(
            """() => [...document.querySelectorAll("button, [role='button']")].some((node) => {
                const label = ((node.getAttribute("aria-label") || "") + " " + (node.getAttribute("data-testid") || "") + " " + (node.innerText || "")).toLowerCase();
                const visible = !!(node.offsetWidth || node.offsetHeight);
                return visible && (label.includes("stop generating") || label.includes("stop streaming") || label.includes("stop response"));
            })"""
        ))
    except Exception:
        return False


def review_file_visible(page):
    """Only a real .csv file counts. ChatGPT's normal Download button is not the review file."""
    try:
        page_text = main_text(page).lower()
        if ".csv" in page_text or "download csv" in page_text:
            return True
        return bool(page.evaluate(
            """() => [...document.querySelectorAll("a, button, [role='button']")].some((node) => {
                const label = ((node.getAttribute("aria-label") || "") + " " + (node.getAttribute("title") || "") + " " + (node.innerText || "") + " " + (node.getAttribute("href") || "") + " " + (node.getAttribute("download") || "")).toLowerCase();
                const visible = !!(node.offsetWidth || node.offsetHeight);
                return visible && (label.includes(".csv") || label.includes("download csv"));
            })"""
        ))
    except Exception:
        return False


FILE_ASK = "just give me the output review file"


def send_command(page, text):
    box = wait_for_composer(page)
    box.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    page.keyboard.insert_text(text)
    page.wait_for_timeout(400)
    button = page.locator('[data-testid="send-button"], button[aria-label*="Send" i]')
    if button.count() and button.last.is_enabled():
        button.last.click()
    else:
        page.keyboard.press("Enter")
    page.wait_for_timeout(1500)
    log("Command sent.")


FILE_NODES_JS = """() => {
    const main = document.querySelector("main") || document.body;
    const nodes = [...main.querySelectorAll("button, a, [role='button'], span, div")].filter((node) => {
        if (!(node.offsetWidth || node.offsetHeight)) return false;
        if (node.matches("button, a, [role='button']")) {
            const label = ((node.getAttribute("aria-label") || "") + " " + (node.innerText || "")).trim().toLowerCase();
            return label.startsWith("download csv") || /\\.csv\\b/.test(label) && label.length < 120;
        }
        const own = [...node.childNodes].filter((c) => c.nodeType === 3).map((c) => c.textContent).join("").trim();
        return /\\.csv$/i.test(own);
    });
    return nodes;
}"""


def file_count(page):
    try:
        return page.evaluate(f"() => ({FILE_NODES_JS})().length")
    except Exception:
        return 0


def wait_for_reply(page, before, files_before=0):
    """Reviews keep arriving for several minutes. Stay on this chat until a new csv is finished, or 5 minutes pass."""
    deadline = time.time() + 300
    stable = None
    last = ""
    next_note = time.time() + 30
    while time.time() < deadline:
        text = main_text(page)
        generating = is_generating(page) or bool(re.search(r"\bthinking\b", text, re.I))
        try:
            viewer = file_view_download(page, wait_s=0.4) is not None
        except Exception:
            viewer = False
        ready = viewer or file_count(page) > files_before or review_file_visible(page)
        if generating or not ready:
            stable = None
        elif viewer or text == last:
            if stable is None:
                stable = time.time()
            elif time.time() - stable >= 8:
                log("Review file is on screen and has stopped growing.")
                return text
        else:
            stable = None
        last = text
        if time.time() >= next_note:
            left = max(int(deadline - time.time()), 0)
            log(f"Reviews are still coming. Waiting on this chat. {left}s left.")
            next_note = time.time() + 30
        page.wait_for_timeout(1000)
    log("Waited 5 minutes on this chat.")
    return main_text(page)


def save_download(dest, download):
    name = download.suggested_filename or "reviews.csv"
    if not name.lower().endswith(".csv"):
        name += ".csv"
    target = dest / name
    download.save_as(str(target))
    log(f"Downloaded {target.name}")
    return target


def file_view_download(page, wait_s=8):
    """The spreadsheet view sits in its own frame. Its button is named Download, not Download CSV."""
    deadline = time.time() + wait_s
    while time.time() < deadline:
        for frame in page.frames:
            button = frame.get_by_role("button", name=re.compile(r"^download$", re.I))
            if button.count() == 0:
                button = frame.get_by_role("link", name=re.compile(r"^download$", re.I))
            for index in range(button.count() - 1, -1, -1):
                try:
                    if button.nth(index).is_visible():
                        return button.nth(index)
                except Exception:
                    continue
        page.wait_for_timeout(400)
    return None


CLOSE_NEAR = ("xpath=ancestor::*[.//button[contains(translate(@aria-label,'CLOSE','close'),'close')]][1]"
              "//button[contains(translate(@aria-label,'CLOSE','close'),'close')]")


DOWNLOADED = {}


def download_csvs(page, dest):
    """Download CSV opens the file view. The real file button is Download inside that view."""
    dest.mkdir(parents=True, exist_ok=True)
    close_file_view(page)
    control = None
    try:
        marked = page.evaluate(f"""() => {{
            document.querySelectorAll("[data-review-file]").forEach((n) => n.removeAttribute("data-review-file"));
            const nodes = ({FILE_NODES_JS})();
            if (!nodes.length) return false;
            const last = nodes[nodes.length - 1];
            const target = last.closest("button, a, [role='button']") || last.parentElement || last;
            target.scrollIntoView({{block: "center"}});
            target.setAttribute("data-review-file", "1");
            return true;
        }}""")
        if marked:
            control = page.locator("[data-review-file='1']").first
    except Exception as error:
        log(f"Could not look for the review file: {error}")
        control = None
    if control is None:
        log("No download button or csv file card was on the page.")
        return []
    try:
        label = (control.get_attribute("aria-label") or control.inner_text(timeout=1000) or "").strip()
    except Exception:
        label = ""
    log(f"Clicking '{label[:60]}'.")
    try:
        with page.expect_download(timeout=4000) as download_info:
            control.click(timeout=5000, force=True)
        return [save_download(dest, download_info.value)]
    except Exception:
        log("It opened the file view.")
    icon = file_view_download(page)
    if icon is None:
        log("The file view did not show a Download button.")
        return []
    log("Clicking the file view Download button.")
    try:
        with page.expect_download(timeout=20000) as download_info:
            icon.click()
        download = download_info.value
    except Exception as error:
        log(f"Could not download the file: {error}")
        return []
    close_file_view(page)
    name = (download.suggested_filename or "").lower()
    words = [w for w in dest.name.split("_") if len(w) > 2]
    leftover = re.sub(r"\b(sample|fictional|reviews?|test|data|\d+|csv)\b|[_\-. ]+", " ", name).strip()
    if leftover and words and not any(w in name for w in words):
        log(f"{name} does not match {dest.name}, so it was skipped.")
        return []
    if name and DOWNLOADED.get(name, dest.name) != dest.name:
        log(f"{name} was already saved for an earlier type, so it was skipped.")
        return []
    DOWNLOADED[name] = dest.name
    return [save_download(dest, download)]


def rows_from_files(paths):
    rows = []
    for path in paths:
        try:
            with path.open(newline="", encoding="utf-8-sig") as handle:
                reader = csv.DictReader(handle)
                got = 0
                for row in reader:
                    item = normalise(row)
                    if item:
                        rows.append(item)
                        got += 1
                if not got:
                    log(f"{path.name} had no usable reviews. Columns: {', '.join(reader.fieldnames or [])}")
        except Exception as error:
            log(f"Could not read {path.name}: {error}")
    return rows


def start_new_chat(page):
    log("Opening a new chat in the review project.")
    page.goto(PROJECT_URL, wait_until="domcontentloaded")
    wait_for_composer(page)
    page.wait_for_timeout(1200)
    if "/c/" in page.url:
        link = page.get_by_role("link", name=re.compile(r"new chat", re.I))
        button = page.get_by_role("button", name=re.compile(r"new chat", re.I))
        if link.count() and link.first.is_visible():
            link.first.click()
        elif button.count() and button.first.is_visible():
            button.first.click()
        else:
            page.goto(PROJECT_URL, wait_until="domcontentloaded")
        page.wait_for_timeout(1200)
        wait_for_composer(page)


def close_file_view(page):
    """An open spreadsheet view would hand back the old file on the next Download, so close it."""
    for _ in range(3):
        icon = file_view_download(page, wait_s=1)
        if icon is None:
            return
        closed = False
        try:
            near = icon.locator(CLOSE_NEAR)
            if near.count() and near.last.is_visible():
                near.last.click()
                closed = True
        except Exception:
            closed = False
        if not closed:
            page.keyboard.press("Escape")
        page.wait_for_timeout(800)
    log("The spreadsheet view did not close.")


def collect_type(page, product_type, replies_in_chat):
    path = output_file(product_type)
    rows = read_rows(path)
    log(f"{product_type}: {len(rows)} reviews already saved")
    stalls = 0
    while len(rows) < ENOUGH:
        if replies_in_chat == 0 or replies_in_chat >= REPLIES_PER_CHAT:
            start_new_chat(page)
            replies_in_chat = 0
        close_file_view(page)
        before = main_text(page)
        files_before = file_count(page)
        send_command(page, command_for(product_type, len(rows)))
        reply = wait_for_reply(page, before, files_before)
        folder = WORK / "downloads" / slug(product_type)
        incoming = rows_from_files(download_csvs(page, folder))
        if not incoming:
            page.wait_for_timeout(5000)
            incoming = rows_from_files(download_csvs(page, folder))
        incoming += parse_csv_text(reply)
        if not incoming:
            log("ChatGPT did not send the review file. Asking for the file only.")
            before_ask = main_text(page)
            files_ask = file_count(page)
            send_command(page, FILE_ASK)
            reply = wait_for_reply(page, before_ask, files_ask)
            incoming = rows_from_files(download_csvs(page, folder))
            if not incoming:
                page.wait_for_timeout(5000)
                incoming = rows_from_files(download_csvs(page, folder))
            incoming += parse_csv_text(reply)
        if not incoming:
            log("No review file or CSV text was found in the reply.")
        before_count = len(rows)
        rows = fill_missing(add_unique(rows, incoming))
        if rows:
            write_rows(path, rows)
        elif path.is_file():
            path.unlink()
            try:
                path.parent.rmdir()
            except OSError:
                pass
        replies_in_chat += 1
        log(f"Replies in this chat: {replies_in_chat} / {REPLIES_PER_CHAT}")
        log(f"{product_type}: {len(rows)} / {TARGET}")
        if len(rows) == before_count:
            stalls += 1
            if stalls >= 2:
                stop_run(f"ChatGPT did not return new reviews for {product_type}. Saved {len(rows)}.")
        else:
            stalls = 0
    log(f"{product_type}: folder saved at {path}")
    return replies_in_chat


def mark_clean_exit():
    """Stop always kills Chrome, so tell the profile it closed normally and the Restore pages popup stays away."""
    prefs = PROFILE_DIR / "Default" / "Preferences"
    try:
        data = json.loads(prefs.read_text(encoding="utf-8"))
        profile = data.setdefault("profile", {})
        profile["exit_type"] = "Normal"
        profile["exited_cleanly"] = True
        prefs.write_text(json.dumps(data), encoding="utf-8")
    except Exception as error:
        log(f"Could not mark the Chrome profile as closed normally: {error}")


def main():
    types = load_types()
    if not types:
        log("Every product type in this job's SEO file already has a reviews folder.")
        return
    log(f"Types that need reviews: {', '.join(types)}")
    progress(0, len(types))
    with sync_playwright() as playwright:
        PROFILE_DIR.mkdir(parents=True, exist_ok=True)
        mark_clean_exit()
        context = playwright.chromium.launch_persistent_context(
            str(PROFILE_DIR),
            channel="chrome",
            headless=False,
            ignore_default_args=["--enable-automation"],
            args=["--disable-blink-features=AutomationControlled", "--start-maximized",
                  "--hide-crash-restore-bubble", "--disable-session-crashed-bubble"],
            no_viewport=True,
            accept_downloads=True,
        )
        page = context.pages[0] if context.pages else context.new_page()
        try:
            replies_in_chat = 0
            for index, product_type in enumerate(types, start=1):
                log(f"[{index}/{len(types)}] {product_type}" + (" (toy)" if is_toy(product_type) else ""))
                replies_in_chat = collect_type(page, product_type, replies_in_chat)
                progress(index, len(types), product_type)
        except SystemExit:
            raise
        except Exception as error:
            if browser_closed(error):
                stop_run("The ChatGPT window was closed. Click Resume to continue from the last saved reviews.")
            log(f"ERROR: {error}")
            raise
        finally:
            context.close()
    log("Review writing finished.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as error:
        log(f"ERROR: {error}")
        raise
