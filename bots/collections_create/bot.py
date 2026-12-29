"""Create Shopify collections from collections_menu.xlsx.

For each collection whose Status is Pending in the Collection Status sheet:
ask the Claude Desktop project for its details (only the collection name is sent),
search the store for a collection with that name and edit it, or open Add collection when
there is none. Fill title, description, page title, meta description, URL handle and the
custom.seo_content metafield, add every product type of that collection from the Collections
Menu sheet to one Type condition, save, then set the Status to Done.
The bot only opens pages under collections_url in config.json.

python bot.py            create every pending collection
python bot.py --dry-run  fill the first pending collection without saving it
python bot.py --login    only open the Shopify Chrome window to log in
"""
import ctypes
import json
import os
import re
import sys
import time
from datetime import date
from html import unescape
from pathlib import Path
from urllib.parse import quote, urlparse

import openpyxl
from playwright.sync_api import Error as PlaywrightError, sync_playwright

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT / "bots" / "3_seo_creation"))
import desktop_chat as dc  # noqa: E402
from desktop_chat import DesktopChat, DesktopClosed  # noqa: E402

dc.OCR_SCRIPT = HERE / "claude_ocr.ps1"  # reads the whole window also when Windows display scaling is above 100%

CFG = json.loads((HERE / "config.json").read_text(encoding="utf-8"))
COLLECTIONS_URL = CFG["collections_url"].split("?")[0].rstrip("/")
ADMIN = "https://admin.shopify.com"
PROJECT = CFG.get("claude_project") or "write collections details"
MENU_FILE = Path(os.environ.get("BOT_MENU_FILE") or ROOT / CFG["menu_file"])
STATUS_SHEET = CFG.get("status_sheet") or "Collection Status"
MENU_SHEET = CFG.get("menu_sheet") or "Collections Menu"
NEW_TYPES_SHEET = CFG.get("new_types_sheet") or "New Product Types"
NEW_COLLECTIONS_SHEET = CFG.get("new_collections_sheet") or "New Collections"
TYPES_COLUMN = CFG.get("types_column") or "Product Types (condition: type equals any)"
MAX_COLLECTIONS = int(CFG.get("max_collections") or 0)
WORK = Path(os.environ.get("BOT_WORK_DIR") or ROOT / "collections" / "collection_bot")
REPLY_DIR = ROOT / "collections" / "collection_replies"  # Claude's answer of every collection, one file each
CREATED_FILE = WORK / "created.json"  # collections saved in Shopify, so a resume never makes them twice
TYPES_FILE = WORK / "types_added.json"  # per new product type, the collections it is already saved in
PROFILE_DIR = ROOT / "browser_profiles" / "shopify"
DEBUG_DIR = WORK / "debug"
LOG_FILE = WORK / "bot_log.txt"
STOP_EXIT_CODE = 4
DONE = "Done"

FIELDS = {
    "title": ("collection name", "collection title", "name", "title"),
    "description": ("collection description", "description"),
    "seo_title": ("seo title", "page title", "meta title"),
    "seo_description": ("seo description", "meta description", "seo meta description"),
    "handle": ("url handle", "handle", "url", "slug"),
    "seo_content": ("seo content",),
}
LABELS = {alias: key for key, aliases in FIELDS.items() for alias in aliases}
REQUIRED = ("title", "description", "seo_title", "seo_description", "handle", "seo_content")


def log(message):
    WORK.mkdir(parents=True, exist_ok=True)
    line = f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {message}"
    print(line, flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")


def progress(done, total, item="", counts=None):
    data = {"done": done, "total": total, "item": item}
    if counts:
        data["counts"] = counts
    print("@@PROGRESS " + json.dumps(data), flush=True)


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


def key(text):
    return re.sub(r"\s+", " ", str(text or "")).strip().lower()


def slug(text):
    return re.sub(r"[^a-z0-9]+", "-", str(text or "").lower()).strip("-") or "collection"


# ------------------------------------------------------------------ Excel
def headers(ws):
    first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    return {key(value): index for index, value in enumerate(first) if value is not None}


def column(cols, name, sheet):
    if key(name) not in cols:
        stop_run(f"The sheet '{sheet}' in {MENU_FILE.name} has no column '{name}'.")
    return cols[key(name)]


def read_sheets():
    """Rows of the status sheet and the product types of every collection in the menu sheet."""
    if not MENU_FILE.is_file():
        stop_run(f"{MENU_FILE} was not found.")
    book = openpyxl.load_workbook(MENU_FILE, read_only=True, data_only=True)
    try:
        for name in (STATUS_SHEET, MENU_SHEET):
            if name not in book.sheetnames:
                stop_run(f"{MENU_FILE.name} has no sheet named '{name}'.")
        ws = book[STATUS_SHEET]
        cols = headers(ws)
        c_name, c_status = column(cols, "Collection Name", STATUS_SHEET), column(cols, "Status", STATUS_SHEET)
        c_handle = cols.get("handle")
        rows = []
        for values in ws.iter_rows(min_row=2, values_only=True):
            name = str(values[c_name] or "").strip() if c_name < len(values) else ""
            if not name:
                continue
            rows.append({
                "name": name,
                "status": str(values[c_status] or "").strip() if c_status < len(values) else "",
                "handle": str(values[c_handle] or "").strip() if c_handle is not None and c_handle < len(values) else "",
            })
        ws = book[MENU_SHEET]
        cols = headers(ws)
        c_name, c_types = column(cols, "Collection Name", MENU_SHEET), column(cols, TYPES_COLUMN, MENU_SHEET)
        types = {}
        for values in ws.iter_rows(min_row=2, values_only=True):
            name = str(values[c_name] or "").strip() if c_name < len(values) else ""
            raw = str(values[c_types] or "") if c_types < len(values) else ""
            if name:
                types[key(name)] = [t.strip() for t in raw.split(";") if t.strip()]
        return rows, types
    finally:
        book.close()


def write_done(updates):
    """updates is {sheet: (name column, names)}: set Status to Done on those rows. False when Excel has the file open."""
    book = openpyxl.load_workbook(MENU_FILE)
    try:
        for sheet, (column_name, names) in updates.items():
            if not names or sheet not in book.sheetnames:
                continue
            ws = book[sheet]
            cols = headers(ws)
            if key(column_name) not in cols or "status" not in cols:
                continue
            c_name, c_status = cols[key(column_name)] + 1, cols["status"] + 1
            wanted = {key(n) for n in names}
            for row in range(2, ws.max_row + 1):
                if key(ws.cell(row, c_name).value) in wanted:
                    ws.cell(row, c_status).value = DONE
        book.save(MENU_FILE)
        return True
    except PermissionError:
        return False
    finally:
        book.close()


def mark_done(names):
    """Done for these collections in the Collection Status sheet and in the New Collections sheet."""
    return write_done({STATUS_SHEET: ("Collection Name", names), NEW_COLLECTIONS_SHEET: ("Collection Name", names)})


def mark_types_done(names):
    return write_done({NEW_TYPES_SHEET: ("Product Type", names)})


def read_new_sheets():
    """Pending rows of New Product Types (type and its collections) and Pending names of New Collections."""
    book = openpyxl.load_workbook(MENU_FILE, read_only=True, data_only=True)
    try:
        new_types, new_collections = [], []
        if NEW_TYPES_SHEET in book.sheetnames:
            ws = book[NEW_TYPES_SHEET]
            cols = headers(ws)
            c_type, c_cols = column(cols, "Product Type", NEW_TYPES_SHEET), column(cols, "Collection", NEW_TYPES_SHEET)
            c_status = column(cols, "Status", NEW_TYPES_SHEET)
            for values in ws.iter_rows(min_row=2, values_only=True):
                cell = lambda c: str(values[c] or "").strip() if c < len(values) else ""
                if cell(c_type) and key(cell(c_status)) == "pending":
                    new_types.append({"type": cell(c_type),
                                      "collections": [c.strip() for c in cell(c_cols).split(";") if c.strip()]})
        if NEW_COLLECTIONS_SHEET in book.sheetnames:
            ws = book[NEW_COLLECTIONS_SHEET]
            cols = headers(ws)
            c_name, c_status = column(cols, "Collection Name", NEW_COLLECTIONS_SHEET), column(cols, "Status", NEW_COLLECTIONS_SHEET)
            for values in ws.iter_rows(min_row=2, values_only=True):
                name = str(values[c_name] or "").strip() if c_name < len(values) else ""
                state = str(values[c_status] or "").strip() if c_status < len(values) else ""
                if name and key(state) == "pending":
                    new_collections.append(name)
        return new_types, new_collections
    finally:
        book.close()


def report(rows):
    pending = sum(1 for r in rows if key(r["status"]) == "pending")
    active = sum(1 for r in rows if key(r["status"]) == key(DONE))
    progress(active, pending + active, counts={"Pending": pending, "Active": active})
    return pending, active


def load_json(path):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_json(path, data):
    WORK.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=1), encoding="utf-8")
    tmp.replace(path)


def load_created():
    return load_json(CREATED_FILE)


def save_created(created):
    save_json(CREATED_FILE, created)


# ------------------------------------------------------------------ Claude
def clean_value(text):
    text = text.strip().strip("*_`").strip()
    text = re.sub(r"\s*\((?:\d+\s*)?(?:characters?|chars?)[^)]*\)\s*$", "", text, flags=re.I)
    if len(text) > 1 and text[0] == text[-1] and text[0] in "\"'“”":
        text = text[1:-1]
    return text.strip().strip("“”").strip()


def label_of(raw):
    word = key(re.sub(r"[*_`#]|\(.*?\)", "", raw)).strip(" :-")
    return LABELS.get(re.sub(r"^\d+[.)]\s*", "", word))  # "3. SEO Title" is SEO Title


LABEL_LINE = re.compile(r"^\s*(?:#{1,6}\s*)?(?:\d+[.)]\s*)?(?:[-*]\s+)?(\**[^:：|]{2,40}?\**)\s*[:：]\s*(.*)$")


def parse_details(text):
    """Field values from Claude's answer: 'Label: value' lines, '## Label' headings or a | Label | value | table."""
    found, current = {}, None
    for line in text.replace("\r", "").splitlines():
        stripped = line.strip()
        if stripped.startswith("```") or re.fullmatch(r"[-*_=]{3,}", stripped):
            continue
        if stripped.startswith("|"):
            cells = [c.strip() for c in stripped.strip("|").split("|")]
            if len(cells) >= 2 and label_of(cells[0]):
                current = label_of(cells[0])
                found[current] = [clean_value(" ".join(cells[1:]))]
            continue
        heading = re.fullmatch(r"(?:#{1,6}\s*|\*\*)\s*([^:*#]+?)\s*:?\s*(?:\*\*)?:?", stripped)
        if not heading and " " in stripped and label_of(stripped):
            heading = re.fullmatch(r"(.+)", stripped)
        if heading and label_of(heading.group(1)):
            current = label_of(heading.group(1))
            found[current] = []
            continue
        m = LABEL_LINE.match(line)
        if m and label_of(m.group(1)):
            current = label_of(m.group(1))
            found[current] = [clean_value(m.group(2))] if m.group(2).strip() else []
            continue
        if current:
            found[current].append(stripped)
    details = {}
    for field, lines in found.items():
        value = "\n".join(lines).strip()
        value = re.sub(r"\n{3,}", "\n\n", value)
        details[field] = clean_value(value) if "\n" not in value else value.strip("*").strip()
    if details.get("handle"):
        details["handle"] = slug(details["handle"].rsplit("/", 1)[-1])
    return details


def missing_fields(details):
    return [f for f in REQUIRED if not details.get(f)]


def get_clipboard():
    user32, kernel32 = ctypes.windll.user32, ctypes.windll.kernel32
    user32.GetClipboardData.restype = ctypes.c_void_p
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    for _ in range(10):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.2)
    else:
        return ""
    try:
        handle = user32.GetClipboardData(13)  # CF_UNICODETEXT
        if not handle:
            return ""
        pointer = kernel32.GlobalLock(handle)
        try:
            return ctypes.wstring_at(pointer) if pointer else ""
        finally:
            kernel32.GlobalUnlock(handle)
    finally:
        user32.CloseClipboard()


def chord(*keys):
    for vk in keys:
        dc._key(vk)
    for vk in reversed(keys):
        dc._key(vk, up=True)
    time.sleep(0.3)


# Claude writes this heading in different ways: "Collection Name", "1. Collection Name", "**Collection Name:** Toys"
ANSWER_START = re.compile(r"^[ \t#*_]*(?:\d+[.)][ \t]*)?[*_]*collection name[ \t*_]*(?::.*)?$", re.I | re.M)


class NotDelivered(RuntimeError):
    """The message did not get into the Claude chat."""


class ClaudeProject:
    """The one main chat of the Claude Desktop project. Claude Desktop does not let other programs read
    its chat, so the bot selects the whole chat (Ctrl+A, Ctrl+C) and reads the text from the clipboard."""

    def __init__(self):
        self.chat = DesktopChat(WORK / "claude_unused.md", log)

    def lines(self):
        return self.chat.ocr(self.chat.focus())

    def find(self, lines, text, below=0):
        want = dc._norm(text)
        return next((l for l in lines if dc._norm(l[2]) == want and l[1] > below), None)

    def open_project(self):
        hwnd = self.chat.chat_mode()
        chord(0x1B)  # after the switch: in the Code area Esc stops what Claude is doing there
        lines = self.chat.ocr(hwnd)
        rect = dc.wintypes.RECT()
        dc.user32.GetWindowRect(hwnd, ctypes.byref(rect))
        top = rect.top + (rect.bottom - rect.top) // 6
        side = rect.left + (rect.right - rect.left) // 4
        if any(dc._norm(PROJECT) == dc._norm(l[2]) and l[1] < top and l[0] > side for l in lines):
            return
        projects = next((l for l in lines if dc._norm(l[2]) == "projects" and l[0] < side), None)
        if not projects:
            raise RuntimeError("the Projects item was not found in the Claude sidebar")
        self.chat._click_line(projects)
        time.sleep(3)
        item = self.find(self.lines(), PROJECT)
        if not item:
            raise RuntimeError(f"the project {PROJECT} was not found on the Claude Projects page")
        self.chat._click_line(item)
        time.sleep(4)
        if not any(dc._norm(PROJECT) == dc._norm(l[2]) and l[1] < top for l in self.lines()):
            raise RuntimeError(f"the project {PROJECT} did not open")
        log(f"  Claude project {PROJECT} is open")

    def message_box(self, lines):
        box = next((l for l in lines if "claudeaquestion" in dc._norm(l[2])
                    or dc._norm(l[2]).startswith("reply")), None)
        if not box:
            raise RuntimeError("the Claude message box was not found (is a message still in the box?)")
        return box

    def copy_chat(self, box):
        """Click the empty margin above the message box, select the whole chat and copy it."""
        text = ""
        for _ in range(3):
            # Another window (the dashboard, Chrome) can be in front: without this the bot copies that one.
            scale = self.chat._scale(self.chat.focus())
            dc._set_clipboard("")
            self.chat._click(box[0] - int(40 * scale), box[1] - int(70 * scale))
            chord(0x11, 0x41)  # Ctrl+A
            chord(0x11, 0x43)  # Ctrl+C
            time.sleep(0.8)
            text = get_clipboard().replace("\r", "")
            if ANSWER_START.search(text):
                break
            time.sleep(1)
        return text

    @staticmethod
    def last_answer(text, name=None):
        """The newest answer in the copied chat; with a name, only when the message just above it is that name."""
        starts = [m.start() for m in ANSWER_START.finditer(text)]
        if not starts:
            return None
        if name is None:
            return text[starts[-1]:]
        # Claude can write a line or two before "Collection Name", so look at the last lines above it. Not further
        # up: an older answer also has the name in it, and then the answer of another collection would be taken.
        above = text[starts[-2] if len(starts) > 1 else 0:starts[-1]]
        lines = [key(l) for l in above.splitlines() if l.strip()]
        return text[starts[-1]:] if key(name) in lines[-6:] else None

    @staticmethod
    def shows(text, name):
        """True when the copied text is the chat with this message in it (not another window or screen)."""
        return any(key(l) == key(name) for l in text.splitlines())

    def typed(self, lines, name, box=None):
        """The line of the message box when this name is still in it (typed, but not sent)."""
        scale = self.chat._scale(self.chat.window())
        rect = dc.wintypes.RECT()
        dc.user32.GetWindowRect(self.chat.window(), ctypes.byref(rect))
        low = rect.top + (rect.bottom - rect.top) * 0.85  # the message box is at the bottom of the window
        for line in lines:
            in_box = abs(line[1] - box[1]) <= 20 * scale if box else line[1] > low
            # OCR can add the + button in front ("4- Scooters") and the cursor at the end ("Scootersl")
            if in_box and dc._letters(name) in dc._letters(line[2]) and len(line[2]) <= len(name) + 5:
                return line
        return None

    def close_survey(self, lines):
        """Claude sometimes puts "How is Claude doing this session?" above the message box: close it with its x."""
        survey = next((l for l in lines if "howisclaudedoing" in dc._norm(l[2])), None)
        if not survey:
            return
        scale = self.chat._scale(self.chat.window())
        self.chat._click(survey[0] + int(1208 * scale), survey[1] + int(8 * scale))
        log("  closed Claude's question 'How is Claude doing this session?'")
        time.sleep(1)

    def deliver(self, name, box):
        """Type the name in the message box and send it. Looks after each step, because a click or a key
        can get lost; NotDelivered when the name did not leave the box."""
        for attempt in range(1, 4):
            scale = self.chat._scale(self.chat.focus())
            lines = self.lines()
            self.close_survey(lines)
            line = self.typed(lines, name, box)
            if not line:
                # well inside the box: its left end has the + button, which opens a menu
                self.chat._click(box[0] + int(300 * scale), box[1] + int(10 * scale))
                if attempt > 1:
                    chord(0x11, 0x41)  # Ctrl+A, so a half typed text is replaced
                self.chat._paste(name, enter=False)
                line = self.typed(self.lines(), name, box)
            if not line:
                log(f"  {name} did not get into the Claude message box ({attempt}/3)")
                self.chat._shot("claude_not_typed")
                chord(0x1B)  # a menu can be open
                continue
            chord(0x0D)  # Enter
            time.sleep(2)
            line = self.typed(self.lines(), name, box)
            if not line:
                return
            log(f"  Enter did not send {name}, clicking the send button")
            left = line[0] + (0 if line[2].lower().startswith(name[:3].lower()) else int(43 * scale))
            self.chat._click(left + int(1218 * scale), line[1] + int(8 * scale))
            time.sleep(2)
            if not self.typed(self.lines(), name, box):
                return
            self.chat._shot("claude_not_sent")
        raise NotDelivered(f"{name} could not be sent in the Claude chat")

    def wait_message_box(self, timeout=30, name=None):
        """The chat of the project can still be loading for a few seconds after it opens."""
        deadline = time.time() + timeout
        while True:
            lines = self.lines()
            line = self.typed(lines, name) if name else None
            if line:
                return line  # left in the box by an earlier try
            try:
                return self.message_box(lines)
            except RuntimeError:
                if time.time() >= deadline:
                    raise
                time.sleep(3)

    def ask(self, name):
        self.open_project()
        box = self.wait_message_box(name=name)
        text = self.copy_chat(box)
        old = self.last_answer(text)
        ready = self.last_answer(text, name)
        if ready and not missing_fields(parse_details(ready)):
            time.sleep(5)
            if self.last_answer(self.copy_chat(box), name) == ready:  # not still being written
                log(f"  Claude already answered {name} in this chat, that answer is used")
                return ready
        self.deliver(name, box)
        log(f"  sent to Claude: {name}")
        start, last, note, wrong, resent = time.time(), None, time.time() + 60, 0, 0
        time.sleep(15)
        while time.time() - start < 900:
            try:
                text = self.copy_chat(box)
                wrong = 0 if self.shows(text, name) else wrong + 1
                if wrong >= 2:
                    log("  the Claude chat is not on the screen, opening it again")
                    self.open_project()
                    box, wrong = self.wait_message_box(name=name), 0
                    text = self.copy_chat(box)
                    if ANSWER_START.search(text) and not self.shows(text, name):
                        # The right chat, its message box is empty and the name is not in it: the message was
                        # lost (another window took the keys), so waiting is no use.
                        if resent >= 3:
                            raise NotDelivered(f"{name} was sent 4 times but never showed in the Claude chat")
                        resent += 1
                        self.deliver(name, box)
                        log(f"  {name} did not reach Claude, sent again ({resent}/3)")
                        time.sleep(15)
                        continue
            except NotDelivered:
                raise
            except RuntimeError as error:
                # do not send the name a second time only because the window could not be read once
                log(f"  the Claude chat could not be read ({error}), trying again")
                time.sleep(5)
                continue
            answer = self.last_answer(text, name)
            if time.time() - start > 60:
                # what the bot sees of the chat, to check why an answer is not taken
                (DEBUG_DIR / "last_copy.txt").write_text(text, encoding="utf-8")
            if answer and answer != old and answer == last and not missing_fields(parse_details(answer)):
                log(f"  Claude answered after {int(time.time() - start)}s")
                return answer
            last = answer
            if time.time() >= note:
                log(f"  still waiting for Claude ({int(time.time() - start)}s so far)")
                note += 60
            time.sleep(6)
        raise TimeoutError(f"Claude did not finish the answer for {name} in 15 minutes")


CLAUDE = None


def ask_claude(name):
    """Claude's details for this collection. Each answer is kept in collection_replies, so a resume reuses it."""
    global CLAUDE
    REPLY_DIR.mkdir(parents=True, exist_ok=True)
    reply = REPLY_DIR / f"{slug(name)}.md"
    if reply.is_file():
        details = parse_details(reply.read_text(encoding="utf-8-sig", errors="replace"))
        if not missing_fields(details):
            log(f"  Claude's saved answer for {name} is used again ({reply.name})")
            return details
    CLAUDE = CLAUDE or ClaudeProject()
    for attempt in range(1, 4):
        try:
            answer = CLAUDE.ask(name)
            break
        except RuntimeError as error:
            log(f"  Claude attempt {attempt}/3 failed: {error}")
            CLAUDE.chat._shot(f"claude_fail_{attempt}")
            if attempt == 3:
                stop_run(f"Claude Desktop could not be used ({error}). Click Resume to try again.")
            time.sleep(3)
    reply.write_text(answer, encoding="utf-8")
    return parse_details(answer)


# ------------------------------------------------------------------ Shopify
def mark_clean_exit():
    prefs = PROFILE_DIR / "Default" / "Preferences"
    try:
        data = json.loads(prefs.read_text(encoding="utf-8"))
        profile = data.setdefault("profile", {})
        profile["exit_type"], profile["exited_cleanly"] = "Normal", True
        prefs.write_text(json.dumps(data), encoding="utf-8")
    except Exception:
        pass


def allowed(url):
    """The bot may only open the collections pages of the store in config.json (and Shopify's login pages)."""
    if url.startswith(("about:", "chrome-error:")):
        return True
    base = url.split("?")[0].split("#")[0].rstrip("/")
    if base == COLLECTIONS_URL or base.startswith(COLLECTIONS_URL + "/"):
        return True
    parts = urlparse(url)
    if parts.hostname == "accounts.shopify.com":
        return True
    return parts.hostname == "admin.shopify.com" and not parts.path.startswith("/store/") and parts.path not in ("", "/")


def guard(context, page):
    def check(route, request):
        if request.is_navigation_request() and request.frame.parent_frame is None and not allowed(request.url):
            log(f"  blocked a page outside the Shopify link: {request.url[:150]}")
            route.abort("blockedbyclient")
        else:
            route.continue_()

    def close_popup(new_page):
        if new_page != page:
            log(f"  closed a new tab the bot is not allowed to use: {new_page.url[:150]}")
            new_page.close()

    context.route("**/*", check)
    context.on("page", close_popup)


def goto(page, url):
    if not allowed(url):
        raise RuntimeError(f"{url} is outside the Shopify link {COLLECTIONS_URL}")
    page.goto(url, wait_until="domcontentloaded")


def on_allowed_page(page):
    if not allowed(page.url):
        raise RuntimeError(f"Shopify left the allowed link and is on {page.url[:150]}")


def launch(playwright, strict=True):
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    mark_clean_exit()
    context = playwright.chromium.launch_persistent_context(
        str(PROFILE_DIR), channel="chrome", headless=False,
        ignore_default_args=["--enable-automation"],
        args=["--disable-blink-features=AutomationControlled", "--start-maximized",
              "--hide-crash-restore-bubble", "--disable-session-crashed-bubble"],
        no_viewport=True,
    )
    page = context.pages[0] if context.pages else context.new_page()
    for extra in context.pages[1:]:
        extra.close()
    if strict:
        guard(context, page)
    return context, page


MAX_REOPENS = 5


class Shopify:
    """The Shopify Chrome window. When it closes in the middle of a run it is opened again and the same step is
    repeated (a collection that was already saved is found in Shopify and edited, so it is not made twice)."""

    def __init__(self, playwright):
        self.playwright, self.reopened = playwright, 0
        self.context, self.page = launch(playwright)

    def close(self):
        try:
            self.context.close()
        except Exception:
            pass

    def run(self, step):
        """step(page), again in a new window if the window was closed (at most MAX_REOPENS times in a run)."""
        while True:
            try:
                return step(self.page)
            except Exception as error:
                if not browser_closed(error) or self.reopened >= MAX_REOPENS:
                    raise
            self.reopened += 1
            log(f"  the Shopify Chrome window closed, opening it again ({self.reopened}/{MAX_REOPENS})")
            self.close()
            time.sleep(3)  # Chrome needs a moment to let go of its profile
            self.context, self.page = launch(self.playwright)


def collapse_navigation(page):
    button = visible(page.get_by_role("button", name="Collapse navigation", exact=True))
    if button:
        try:
            button.click()
            time.sleep(0.6)
        except Exception:
            pass


def shot(page, name):
    try:
        DEBUG_DIR.mkdir(parents=True, exist_ok=True)
        path = DEBUG_DIR / f"{name}_{int(time.time())}.png"
        page.screenshot(path=str(path), full_page=True)
        log(f"  screenshot saved: {path}")
    except Exception as error:
        log(f"  screenshot failed: {error}")


def visible(locator):
    try:
        for i in range(locator.count()):
            if locator.nth(i).is_visible():
                return locator.nth(i)
    except Exception:
        pass
    return None


def wait_visible(make, what, timeout=30):
    deadline = time.time() + timeout
    while time.time() < deadline:
        found = visible(make())
        if found:
            return found
        time.sleep(0.5)
    raise RuntimeError(f"{what} was not found on the Shopify page")


def add_collection_button(page):
    name = re.compile(r"^\s*(add|create) collection\s*$", re.I)
    return page.get_by_role("link", name=name).or_(page.get_by_role("button", name=name))


def wait_logged_in(page, url=COLLECTIONS_URL):
    deadline, note, retry = time.time() + 900, 0, time.time() + 20
    while time.time() < deadline:
        if page.url.startswith(COLLECTIONS_URL) and visible(add_collection_button(page)):
            collapse_navigation(page)
            return
        on_login = "accounts.shopify.com" in page.url or "/login" in page.url
        if not on_login and time.time() >= retry:
            goto(page, url)
            retry = time.time() + 20
        if time.time() >= note:
            log("  waiting for the Shopify collections page. Log in to Shopify in the Chrome window if it asks.")
            note = time.time() + 60
        time.sleep(1)
    stop_run("Shopify did not open the collections page in 15 minutes (not logged in?).")


def find_existing(page, name):
    """The admin link of the collection that already has exactly this title, or None."""
    url = f"{COLLECTIONS_URL}?query={quote(name)}"
    goto(page, url)
    wait_logged_in(page, url)
    deadline = time.time() + 15
    while time.time() < deadline:
        links = page.locator('a[href*="/collections/"]')
        for i in range(links.count()):
            link = links.nth(i)
            href = link.get_attribute("href") or ""
            if re.search(r"/collections/\d+$", href) and key(link.inner_text()) == key(name):
                return href if href.startswith("http") else ADMIN + href
        if visible(page.get_by_text(re.compile(r"no collections found", re.I))):
            return None
        time.sleep(1)
    return None


def open_new_collection(page):
    goto(page, COLLECTIONS_URL)
    wait_logged_in(page)
    visible(add_collection_button(page)).click()
    page.wait_for_url(re.compile(r"/collections/new"), timeout=60000)
    on_allowed_page(page)
    wait_visible(lambda: title_field(page), "The Title box")
    collapse_navigation(page)
    time.sleep(1.5)


def open_existing(page, url):
    goto(page, url)
    try:
        wait_visible(lambda: title_field(page), "The Title box", timeout=60)
    except RuntimeError:
        # Shopify sometimes leaves the page blank: load it once more before giving up.
        log("    the collection page stayed blank, loading it again")
        goto(page, url)
        wait_visible(lambda: title_field(page), "The Title box", timeout=60)
    on_allowed_page(page)
    collapse_navigation(page)
    time.sleep(2)


def title_field(page):
    return page.get_by_placeholder("Collection name", exact=True)


def fill_input(field, text):
    field.click()
    field.fill(text)
    if field.input_value().strip() != text.strip():
        raise RuntimeError(f"the text did not stay in the box: {text[:60]!r}")


def fill_description(page, text):
    deadline, editor = time.time() + 20, None
    while time.time() < deadline and not editor:
        editor = visible(page.get_by_role("textbox", name="Collection description", exact=True))
        if not editor and page.locator('iframe[id^="collection-description"]').count():
            editor = page.frame_locator('iframe[id^="collection-description"]').locator("body")
        if not editor:
            time.sleep(0.5)
    try:
        editor.click(timeout=15000)
    except Exception:
        raise RuntimeError("the Description box was not found")
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    for index, line in enumerate(lines):
        if index:
            page.keyboard.press("Enter")
        page.keyboard.insert_text(line)
    time.sleep(0.5)
    typed = key(editor.inner_text())
    if key(lines[0])[:40] not in typed:
        raise RuntimeError("the description did not appear in the Description box")


def open_seo(page):
    """The Edit button of the Search engine listing card opens Page title, Meta description and URL handle."""
    page_title = lambda: page.get_by_label(re.compile(r"^\s*page title", re.I))
    if visible(page_title()):
        return
    button = page.get_by_role("button", name="Edit", exact=True).last
    try:
        button.scroll_into_view_if_needed(timeout=10000)
        button.click()
    except Exception:
        raise RuntimeError("the Edit button of Search engine listing was not found")
    wait_visible(page_title, "The Page title box", timeout=15)


def fill_seo(page, details):
    open_seo(page)
    fill_input(visible(page.get_by_label(re.compile(r"^\s*page title", re.I))), details["seo_title"])
    fill_input(visible(page.get_by_label(re.compile(r"^\s*meta description", re.I))), details["seo_description"])
    fill_input(visible(page.get_by_label(re.compile(r"url (and )?handle", re.I))), details["handle"])


PICKER_OPTION = "s-internal-picker-option"  # one row in the attribute list and in the product type suggestions


def pick_option(page, text, timeout=10):
    """Click the row in the open picker whose text is exactly this. Returns "unsure" when the normal click
    did not work and the caller must check that the value was really taken."""
    exact = re.compile(rf"^\s*{re.escape(text)}\s*$", re.I)
    deadline = time.time() + timeout
    while time.time() < deadline:
        item = visible(page.locator(PICKER_OPTION).filter(has_text=exact))
        if item:
            try:
                item.click(timeout=5000)
                return True
            except PlaywrightError as error:
                if browser_closed(error):
                    raise
            # The picker can be drawn partly below the window ("outside of the viewport"): click it by script.
            try:
                item.evaluate("e => e.click()", timeout=3000)
            except PlaywrightError as error:
                if browser_closed(error):
                    raise
            return "unsure"
        time.sleep(0.5)
    return False


def type_taken(group, value, timeout=8):
    """True once this product type is one of the selected values of the Type condition."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        if key(value) in {key(name) for name in group.evaluate(GROUP_VALUES)}:
            return True
        time.sleep(0.5)
    return False


TYPE_GROUP = "Product type values"
MAX_TYPES_PER_CONDITION = 60  # Shopify allows 60 condition values in one source; the + under the sources adds another
GROUP_VALUES = """g => {
    const found = [];
    const walk = (root) => root.querySelectorAll('*').forEach((e) => {
        const label = e.getAttribute('aria-label') || '';
        if (label.startsWith('Selected value: ')) found.push(label.slice(16).trim());
        if (e.shadowRoot) walk(e.shadowRoot);
    });
    walk(g.getRootNode().host || g);
    return found;
}"""


def type_groups(page):
    groups = page.get_by_role("group", name=TYPE_GROUP)
    return [groups.nth(i) for i in range(groups.count()) if groups.nth(i).is_visible()]


def new_type_condition(page, new_source=False):
    """Add condition > Type (in a new source when the last one is full); returns the new, empty Type condition."""
    before = len(type_groups(page))
    adds = lambda: page.get_by_role("button", name="Add condition", exact=True)
    if new_source:
        count = adds().count()
        wait_visible(lambda: page.get_by_role("button", name="Add source", exact=True), "The + (Add source) button").click()
        deadline = time.time() + 10
        while time.time() < deadline and adds().count() <= count:
            time.sleep(0.5)
        log(f"    {MAX_TYPES_PER_CONDITION} types is Shopify's limit for one source, added source {before + 1} with + ")
    shown = [adds().nth(i) for i in range(adds().count()) if adds().nth(i).is_visible()]
    if not shown:
        raise RuntimeError("the Add condition button was not found on the Shopify page")
    add = shown[-1] if new_source else shown[0]
    add.click()
    time.sleep(1)
    if not pick_option(page, "Type"):
        raise RuntimeError("the attribute 'Type' was not in the Add condition list")
    deadline = time.time() + 10
    while time.time() < deadline:
        groups = type_groups(page)
        if len(groups) > before:
            return groups[-1]
        time.sleep(0.5)
    raise RuntimeError("the new Type condition did not appear")


SKIPPED_TYPES = []  # types Shopify showed no suggestion for in this run (not in any Shopify product yet?)


def report_skipped_types(collection):
    """Note the types a saved collection does not have, so they can be added later."""
    if not SKIPPED_TYPES:
        return
    line = f"{date.today().isoformat()}\t{collection}\t{', '.join(SKIPPED_TYPES)}\n"
    DEBUG_DIR.mkdir(parents=True, exist_ok=True)
    with (WORK / "skipped_types.txt").open("a", encoding="utf-8") as handle:
        handle.write(line)
    log(f"    saved WITHOUT these types (noted in skipped_types.txt): {', '.join(SKIPPED_TYPES)}")
    SKIPPED_TYPES.clear()


def click_type_add(page, groups, index, attempts=4):
    """Click the + of a Type condition so its value list opens. On a slow Shopify page the long list of types
    is still being drawn: the + can be "outside of the viewport" or not there yet, so wait and try again."""
    for attempt in range(1, attempts + 1):
        if attempt > 1:
            time.sleep(3)
            shown = type_groups(page)  # the groups can be drawn again while the page loads
            if index < len(shown):
                groups[index] = shown[index]
        add = groups[index].get_by_role("button", name="Add", exact=True)
        try:
            add.click(timeout=5000)
            return
        except PlaywrightError as error:
            if browser_closed(error):
                raise
            last = error
        # The click often did open the type list even when Playwright reports a timeout: then just type.
        if visible(page.locator(PICKER_OPTION)):
            return
        # The Type card sticks to the side of the page, so Playwright can call a + that is on screen
        # "outside of the viewport": click where it is drawn with the mouse.
        try:
            box = add.bounding_box(timeout=3000)
            size = page.viewport_size or page.evaluate("({width: innerWidth, height: innerHeight})")
            if box and 0 <= box["y"] < size["height"] and 0 <= box["x"] < size["width"]:
                page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
                for _ in range(6):
                    time.sleep(0.5)
                    if visible(page.locator(PICKER_OPTION)):
                        return
        except PlaywrightError as error:
            if browser_closed(error):
                raise
            last = error
        try:
            add.scroll_into_view_if_needed(timeout=3000)
            add.evaluate("b => b.click()", timeout=3000)
            for _ in range(6):
                time.sleep(0.5)
                if visible(page.locator(PICKER_OPTION)):
                    return
        except PlaywrightError as error:
            if browser_closed(error):
                raise
            last = error
    raise RuntimeError(f"the + of the Type condition could not be clicked ({str(last).splitlines()[0]})")


def add_type_condition(page, types, remove_extra=True):
    """Put every product type of the Excel list into Type conditions (a new source with + after every 60),
    then (with remove_extra) remove the types Excel does not have. Returns how many types were added."""
    SKIPPED_TYPES.clear()
    groups = type_groups(page)
    if not groups and not remove_extra:
        # An existing collection: on a slow Shopify page its Type condition can still be loading.
        # Wait for it, so a second Type condition is never made by mistake.
        deadline = time.time() + 30
        while not groups and time.time() < deadline:
            time.sleep(1)
            groups = type_groups(page)
        if not groups and not visible(page.get_by_role("button", name="Add condition", exact=True)):
            raise RuntimeError("the conditions of this collection did not load (Shopify page error?)")
    groups = groups or [new_type_condition(page)]
    counts = [len(group.evaluate(GROUP_VALUES)) for group in groups]
    current = [name for group in groups for name in group.evaluate(GROUP_VALUES)]
    have = {key(name) for name in current}
    todo = [t for t in types if key(t) not in have]
    if have:
        log(f"    {len(types) - len(todo)} types are already in the condition, {len(todo)} to add")
    missing = []
    for value in todo:
        index = next((i for i, n in enumerate(counts) if n < MAX_TYPES_PER_CONDITION), None)
        if index is None:
            groups.append(new_type_condition(page, new_source=True))
            counts.append(0)
            index = len(groups) - 1
        click_type_add(page, groups, index)
        time.sleep(1)
        page.keyboard.insert_text(value)
        picked = pick_option(page, value, timeout=8)
        if not picked:
            # A slow Shopify can take longer to show the suggestion: close the list and try once more.
            page.keyboard.press("Escape")
            time.sleep(2)
            log(f"    no suggestion yet for '{value}', trying again")
            click_type_add(page, groups, index)
            time.sleep(1.5)
            page.keyboard.insert_text(value)
            picked = pick_option(page, value, timeout=20)
        if picked == "unsure" and not type_taken(groups[index], value):
            raise RuntimeError(f"the type '{value}' was in the list but could not be selected")
        if picked:
            counts[index] += 1
            log(f"    type added: {value}")
        else:
            missing.append(value)
            page.keyboard.press("Escape")
            log(f"    no suggestion showed for '{value}', skipped")
            SKIPPED_TYPES.append(value)
        time.sleep(0.8)
    if todo and len(missing) == len(todo) and not have:
        raise RuntimeError("none of the product types are in Shopify: " + ", ".join(types))
    if not remove_extra:
        if missing:
            raise RuntimeError("no suggestion showed for: " + ", ".join(missing))
        return len(todo)
    wanted = {key(t) for t in types}
    for name in current:
        if key(name) in wanted:
            continue
        remove = visible(page.get_by_role("button", name=f"Remove {name}", exact=True))
        if not remove:
            raise RuntimeError(f"the type '{name}' is not in the Excel list but its Remove button was not found")
        chip = visible(page.get_by_role("button", name=f"Selected value: {name}", exact=True))
        if chip:
            chip.hover()
            time.sleep(0.4)
        try:
            remove.click(timeout=3000)
        except Exception:
            remove.evaluate("b => b.click()")
        time.sleep(0.8)
        if visible(page.get_by_role("button", name=f"Remove {name}", exact=True)):
            raise RuntimeError(f"the type '{name}' could not be removed from the condition")
        log(f"    type removed (not in Excel): {name}")


SEO_CONTENT_FIELD = "custom.seo_content"
PASTE_HTML = """(el, html) => {
    const data = new DataTransfer();
    data.setData('text/html', html);
    data.setData('text/plain', html.replace(/<[^>]+>/g, ' '));
    el.dispatchEvent(new InputEvent('beforeinput', {inputType: 'insertFromPaste', dataTransfer: data,
                                                    bubbles: true, cancelable: true}));
}"""


def as_html(text):
    text = text.strip()
    if re.search(r"<(p|h[1-6]|ul|ol|li|div)\b", text, re.I):
        return text
    return "".join(f"<p>{line.strip()}</p>" for line in text.splitlines() if line.strip())


def open_editor(page):
    """The rich text box of the metafield window: the biggest visible editable box on the page."""
    deadline = time.time() + 15
    while time.time() < deadline:
        boxes = page.locator('[contenteditable="true"]:visible')
        best, area = None, 0
        for i in range(boxes.count()):
            box = boxes.nth(i).bounding_box()
            if box and box["y"] >= 0 and box["width"] * box["height"] > area:
                best, area = boxes.nth(i), box["width"] * box["height"]
        if best and area > 100000:
            return best
        time.sleep(0.5)
    raise RuntimeError(f"the {SEO_CONTENT_FIELD} text box did not open")


def fill_seo_content(page, content):
    """Metafields > custom.seo_content > Add (or its current text) opens a rich text window; paste the HTML, Done."""
    field = page.locator("fieldset").filter(has=page.get_by_text(SEO_CONTENT_FIELD, exact=True))
    if not field.count():
        raise RuntimeError(f"the {SEO_CONTENT_FIELD} metafield was not found in Metafields")
    field = field.first
    field.scroll_into_view_if_needed()
    time.sleep(0.5)
    empty = visible(field.locator(".empty-prompt"))
    if empty:
        empty.click()
    else:
        label = field.get_by_text(SEO_CONTENT_FIELD, exact=True).first.bounding_box()
        page.mouse.click(label["x"] + label["width"] + 140, label["y"] + label["height"] / 2)
    editor = open_editor(page)
    editor.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    html = as_html(content)
    editor.evaluate(PASTE_HTML, html)
    time.sleep(1)
    # The box shows "&" where the HTML has "&amp;", so compare the decoded text.
    first = key(unescape(re.sub(r"<[^>]+>", " ", html)))[:40]
    if first and first not in key(editor.inner_text()):
        raise RuntimeError(f"the SEO content did not appear in the {SEO_CONTENT_FIELD} box")
    modal = page.locator(f's-internal-modal[heading="{SEO_CONTENT_FIELD}"]')
    done = lambda: modal.get_by_role("button", name="Done", exact=True)
    wait_visible(done, "The Done button", timeout=10).click()
    deadline = time.time() + 10
    while time.time() < deadline and visible(done()):
        time.sleep(0.5)
    if visible(done()):
        raise RuntimeError(f"the {SEO_CONTENT_FIELD} window did not close after Done")


def save_button(page):
    return visible(page.get_by_role("button", name=re.compile(r"^\s*save\s*$", re.I)))


def save_errors(page):
    errors = [t.strip() for t in page.locator('[role="alert"], .Polaris-Banner').all_inner_texts() if t.strip()]
    return f": {' | '.join(errors)[:300]}" if errors else ""


def save_collection(page, existing):
    wait_visible(lambda: page.get_by_role("button", name=re.compile(r"^\s*save\s*$", re.I)), "The Save button").click()
    if not existing:
        try:
            page.wait_for_url(re.compile(r"/collections/\d+"), timeout=60000)
        except Exception:
            raise RuntimeError("Shopify did not save the collection" + save_errors(page))
        return page.url
    deadline = time.time() + 60
    while time.time() < deadline:
        time.sleep(1)
        button = save_button(page)
        if not button or button.is_disabled():
            return page.url
    raise RuntimeError("Shopify did not save the changes" + save_errors(page))


def fill_in_shopify(page, name, details, types, dry_run=False):
    """Edit the collection with this title if the store already has it, otherwise create it."""
    existing = find_existing(page, name)
    if not existing and key(details["title"]) != key(name):
        existing = find_existing(page, details["title"])
    if existing:
        log(f"    already in Shopify, editing it: {existing}")
        open_existing(page, existing)
    else:
        log("    not in Shopify yet, creating it")
        open_new_collection(page)
    fill_input(visible(title_field(page)), details["title"])
    log(f"    title: {details['title']}")
    fill_description(page, details["description"])
    log("    description added")
    fill_seo(page, details)
    log(f"    page title, meta description and URL handle ({details['handle']}) added")
    add_type_condition(page, types)
    fill_seo_content(page, details["seo_content"])
    log(f"    SEO content added to {SEO_CONTENT_FIELD}")
    on_allowed_page(page)
    if dry_run:
        return ""
    return save_collection(page, bool(existing))


def add_new_types(page, new_types, dry_run=False):
    """Add every Pending product type of the New Product Types sheet to each of its collections (only add,
    nothing is removed) and set it to Done once it is in all of them. Returns the types that stay Pending."""
    added = load_json(TYPES_FILE)
    failed, unsaved = [], []
    for index, row in enumerate(new_types, start=1):
        name = row["type"]
        log(f"[type {index}/{len(new_types)}] {name} -> {', '.join(row['collections']) or '(no collection)'}")
        if not row["collections"]:
            log(f"  SKIPPED: {name} has no collection in the '{NEW_TYPES_SHEET}' sheet")
            failed.append(name)
            continue
        saved_in = set(added.get(key(name), []))
        complete = True
        for collection in row["collections"]:
            if key(collection) in saved_in:
                log(f"    already added to {collection} in an earlier run")
                continue
            try:
                url = find_existing(page, collection)
                if not url:
                    # The title Claude wrote can differ from the sheet name (e.g. "Arbours" vs "Arbors"):
                    # use the link saved when the bot created it.
                    url = load_created().get(key(collection), {}).get("url")
                    if url:
                        log(f"    found by its saved link (the Shopify title differs): {url}")
                if not url:
                    raise RuntimeError(f"the collection '{collection}' is not in Shopify")
                open_existing(page, url)
                count = add_type_condition(page, [name], remove_extra=False)
                on_allowed_page(page)
                if dry_run:
                    log(f"Dry run finished: {name} is filled in {collection} but not saved. Close the window when done.")
                    page.wait_for_event("close", timeout=0)
                    raise SystemExit(0)
                if count:
                    save_collection(page, True)
                    log(f"    saved in {collection}")
                else:
                    log(f"    {collection} already has this type")
            except (RuntimeError, PlaywrightError) as error:
                if browser_closed(error):
                    raise
                shot(page, slug(f"{name}-{collection}"))
                log(f"    FAILED for {collection}: {error}")
                complete = False
                continue
            saved_in.add(key(collection))
            added[key(name)] = sorted(saved_in)
            save_json(TYPES_FILE, added)
        if not complete:
            failed.append(name)
            continue
        unsaved.append(name)
        if mark_types_done(unsaved):
            log(f"  status set to Done: {', '.join(unsaved)}")
            unsaved = []
        else:
            log(f"  {MENU_FILE.name} is open in Excel, Done is written when it is closed")
    if unsaved and not mark_types_done(unsaved):
        stop_run(f"Product types were added in Shopify, but {MENU_FILE.name} is open in Excel so Done was not written "
                 f"for {', '.join(unsaved)}. Close Excel and click Resume (they will not be added again).")
    return failed


# ------------------------------------------------------------------ run
def login_only():
    with sync_playwright() as playwright:
        context, page = launch(playwright, strict=False)
        page.goto(COLLECTIONS_URL, wait_until="domcontentloaded")
        log("Log in to Shopify in this window. Close the window when you are done.")
        page.wait_for_event("close", timeout=0)
        context.close()


def catch_up_done(rows):
    """Write the Done of earlier runs that could not be written (Excel was open, or the run was stopped)."""
    created = load_created()
    done_names = {key(r["name"]) for r in rows if key(r["status"]) == key(DONE)}
    new_types, new_collections = read_new_sheets()
    finished = [r["name"] for r in rows if key(r["status"]) == "pending" and key(r["name"]) in created]
    finished += [n for n in new_collections if key(n) in done_names or key(n) in created]
    added = load_json(TYPES_FILE)
    types_finished = [t["type"] for t in new_types
                      if t["collections"] and {key(c) for c in t["collections"]} <= set(added.get(key(t["type"]), []))]
    if finished:
        log(f"Already in Shopify from an earlier run, setting Done: {', '.join(finished)}")
    if types_finished:
        log(f"Product types already added in an earlier run, setting Done: {', '.join(types_finished)}")
    if (finished and not mark_done(finished)) or (types_finished and not mark_types_done(types_finished)):
        stop_run(f"{MENU_FILE.name} is open in Excel. Close it and click Resume.")
    return bool(finished or types_finished)


def main(dry_run=False):
    rows, types = read_sheets()
    if catch_up_done(rows):
        rows, types = read_sheets()
    new_types, _ = read_new_sheets()
    created = load_created()
    pending_rows = [r for r in rows if key(r["status"]) == "pending"]
    pending, active = report(rows)
    log(f"Collections: {pending} pending, {active} active (Done). New product types: {len(new_types)} pending.")
    if not pending_rows and not new_types:
        log("No collection and no new product type has the status Pending.")
        return
    if MAX_COLLECTIONS:
        pending_rows = pending_rows[:MAX_COLLECTIONS]
    if dry_run:
        pending_rows = pending_rows[:1]
        new_types = new_types[:1]
        log("Dry run: the first pending collection (or else the first new product type) is filled in Shopify "
            "but not saved.")
    failed, unsaved, failed_types = [], [], []
    with sync_playwright() as playwright:
        shopify = Shopify(playwright)
        try:
            # Open the Shopify page right away, so the window is not blank while Claude writes the first answer.
            try:
                shopify.run(lambda page: goto(page, COLLECTIONS_URL))
                log("Shopify Chrome window is open on the collections page (it is filled after Claude answers).")
            except Exception as error:
                if browser_closed(error):
                    raise
                log(f"  Shopify page did not load yet ({error}), it is tried again before filling")
            for index, row in enumerate(pending_rows, start=1):
                name = row["name"]
                log(f"[{index}/{len(pending_rows)}] {name}")
                print("@@PROGRESS " + json.dumps({"done": active, "total": pending + active, "item": name,
                                                  "counts": {"Pending": pending, "Active": active}}), flush=True)
                product_types = types.get(key(name)) or []
                if not product_types:
                    log(f"  SKIPPED: {name} has no product types in the '{MENU_SHEET}' sheet")
                    failed.append(name)
                    continue
                details = ask_claude(name)
                details.setdefault("title", name)
                if not details.get("handle") and row["handle"]:
                    details["handle"] = row["handle"]
                lost = missing_fields(details)
                if lost:
                    log(f"  SKIPPED: Claude's answer has no {', '.join(lost)} (see {REPLY_DIR / (slug(name) + '.md')})")
                    failed.append(name)
                    continue
                try:
                    url = shopify.run(lambda page: fill_in_shopify(page, name, details, product_types, dry_run))
                except (RuntimeError, PlaywrightError) as error:
                    if browser_closed(error):
                        raise
                    shot(shopify.page, slug(name))
                    log(f"  FAILED in Shopify: {error}")
                    failed.append(name)
                    continue
                if dry_run:
                    log("Dry run finished. Check the form in Chrome. It is not saved. Close the window when done.")
                    shopify.page.wait_for_event("close", timeout=0)
                    return
                created[key(name)] = {"name": name, "url": url, "date": date.today().isoformat()}
                save_created(created)
                log(f"  saved in Shopify: {url}")
                report_skipped_types(name)
                unsaved.append(name)
                if mark_done(unsaved):
                    log(f"  status set to Done: {', '.join(unsaved)}")
                    unsaved = []
                else:
                    log(f"  {MENU_FILE.name} is open in Excel, Done is written when it is closed")
                pending, active = pending - 1, active + 1
                progress(active, pending + active, name, {"Pending": pending, "Active": active})
            if unsaved and mark_done(unsaved):
                log(f"  status set to Done: {', '.join(unsaved)}")
                unsaved = []
            if new_types and not (MAX_COLLECTIONS and pending):
                log(f"New product types: {len(new_types)} pending (each is only added, nothing is removed)")
                failed_types = shopify.run(lambda page: add_new_types(page, new_types, dry_run))
        except SystemExit:
            raise
        except DesktopClosed:
            stop_run("The Claude Desktop window was closed. Open Claude Desktop, then click Resume.")
        except Exception as error:
            if browser_closed(error):
                stop_run("The Shopify Chrome window was closed. Click Resume to continue.")
            raise
        finally:
            shopify.close()
    if unsaved and not mark_done(unsaved):
        stop_run(f"Saved in Shopify, but {MENU_FILE.name} is open in Excel so Done was not written for "
                 f"{', '.join(unsaved)}. Close Excel and click Resume (they will not be created again).")
    problems = []
    if failed:
        problems.append(f"{len(failed)} collections were not created and stay Pending: {', '.join(failed)}")
    if failed_types:
        problems.append(f"{len(failed_types)} product types were not added everywhere and stay Pending: "
                        f"{', '.join(failed_types)}")
    if problems:
        stop_run(". ".join(problems) + f". Screenshots are in {DEBUG_DIR}.")
    if pending:
        log(f"Done with the {len(pending_rows)} collections of this run (max_collections). {pending} are still Pending.")
    else:
        log("Every pending collection and new product type is done.")


if __name__ == "__main__":
    try:
        if "--login" in sys.argv:
            login_only()
        else:
            main(dry_run="--dry-run" in sys.argv)
    except SystemExit:
        raise
    except Exception as error:
        log(f"ERROR: {error}")
        raise
