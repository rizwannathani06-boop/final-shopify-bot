"""
Drive the ChatGPT project UI and save edited product images.

Only SKUs listed in input.xlsx are processed. Each chat handles 3 products,
then a new chat is opened in the same project.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import os
import re
import sys
import time
import traceback
from dataclasses import dataclass
from pathlib import Path

import openpyxl
from PIL import Image
from playwright.sync_api import Page, TimeoutError as PlaywrightTimeout
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent
IMAGES_DIR = Path(os.environ.get("BOT_IMAGES_DIR") or ROOT / "renamed_images")
INPUT_FILE = Path(os.environ.get("BOT_INPUT_FILE") or ROOT / "input.xlsx")
OUTPUT_DIR = Path(os.environ.get("BOT_OUTPUT_DIR") or ROOT / "output")
BOT_DIR = Path(os.environ.get("BOT_WORK_DIR") or ROOT / "bot_data")  # log, state, error screenshots
PROFILE_DIR = ROOT / "bot_data" / "chrome-profile"
LOG_FILE = BOT_DIR / "run.log"
ERROR_DIR = BOT_DIR / "errors"
STATE_FILE = BOT_DIR / "state.json"

PROJECT_URL = "https://chatgpt.com/g/g-p-6ae33e89a2188191bd61db282252ff4e/project"
PLUGIN_RE = re.compile(r"universal\s+ecomm+er+e?ce\s+images", re.I)
IMAGE_EXTS = {".webp", ".jpg", ".jpeg", ".png"}
INDEX_RE = re.compile(r"-(\d+)$")

PLUGIN_COMMAND = "Use this plugin in this chat to generate images"
FIRST_PRODUCT_TEXT = "I am uploading images for one product"
NEXT_PRODUCT_TEXT = "Now this is for next product"
WHITE_COMMAND = "Change this image background to white dont change anything else"

LIMIT_RE = re.compile(
    r"(hit|reached|exceeded)[^.]{0,60}limit|limit[^.]{0,60}(reset|try again)|try again (later|after|in )"
    r"|rate limit|usage cap",
    re.I,
)
LIMIT_EXIT_CODE = 3
STOP_EXIT_CODE = 4
NET_CHECK_S = 30
TRIAL = False


class LimitReached(Exception):
    pass


class NetworkLost(Exception):
    pass


def status(state: str, message: str = "") -> None:
    print("@@STATUS " + json.dumps({"state": state, "until": None, "message": message}), flush=True)


def internet_ok() -> bool:
    import socket
    for host, port in (("chatgpt.com", 443), ("8.8.8.8", 53), ("1.1.1.1", 443)):
        try:
            socket.create_connection((host, port), timeout=5).close()
            return True
        except OSError:
            continue
    return False


def wait_for_internet() -> None:
    """Pause while the connection is down; the dashboard shows 'No internet - waiting'."""
    if internet_ok():
        return
    log("The internet connection is down. The bot is paused and continues when it is back...")
    status("offline", "No internet connection. The bot is paused and continues automatically "
                      "with the next unfinished image when the connection is back.")
    while not internet_ok():
        time.sleep(5)
    log("The internet connection is back.")
    status("running")


def check_internet(next_check: list) -> None:
    """Raise NetworkLost if the connection is down (checked every NET_CHECK_S seconds)."""
    if time.time() >= next_check[0]:
        next_check[0] = time.time() + NET_CHECK_S
        if not internet_ok():
            raise NetworkLost("the internet connection was lost while waiting for ChatGPT")


def browser_closed(error: BaseException) -> bool:
    text = f"{type(error).__name__} {error}".lower()
    return any(s in text for s in ("targetclosederror", "has been closed", "target closed", "browser closed",
                                   "browser has disconnected"))


def stop_run(reason: str) -> None:
    log(f"STOPPED: {reason}")
    status("stopped", reason)
    raise SystemExit(STOP_EXIT_CODE)


PRODUCTS_PER_CHAT = 3
REPLY_TIMEOUT_S = 360
IMAGE_TIMEOUT_S = 600
LOGIN_TIMEOUT_S = 1800


def log(message: str) -> None:
    BOT_DIR.mkdir(parents=True, exist_ok=True)
    line = f"[{time.strftime('%H:%M:%S')}] {message}"
    print(line, flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")


@dataclass
class Product:
    sku: str
    all_images: list[Path]
    regular: list[Path]
    white: list[Path]

    def pending_regular(self) -> list[tuple[int, Path]]:
        pending = []
        for index, path in enumerate(self.regular, start=1):
            if not output_done(self.sku, path.name):
                pending.append((index, path))
        return pending

    def pending_white(self) -> list[Path]:
        return [path for path in self.white if not output_done(self.sku, path.name)]

    def is_complete(self) -> bool:
        return not self.pending_regular() and not self.pending_white()


def output_path(sku: str, filename: str) -> Path:
    return OUTPUT_DIR / sku / filename


def output_done(sku: str, filename: str) -> bool:
    path = output_path(sku, filename)
    return path.exists() and path.stat().st_size > 1024


def image_index(path: Path) -> int:
    match = INDEX_RE.search(path.stem)
    return int(match.group(1)) if match else 10**9


def is_white_image(path: Path) -> bool:
    stem = re.sub(r"[-_]+", " ", path.stem).strip().lower()
    stem = re.sub(r"\s+", " ", stem)
    return stem == "white background"


def read_skus(path: Path) -> list[str]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            raise SystemExit(f"No rows in {path}")
        column = 0
        for index, cell in enumerate(header):
            if str(cell or "").strip().lower() == "sku":
                column = index
                break
        skus = []
        for row in rows:
            if not row or row[column] is None:
                continue
            sku = str(row[column]).strip()
            if sku:
                skus.append(sku)
        return skus
    finally:
        workbook.close()


def load_products(skus: list[str]) -> list[Product]:
    missing = []
    products = []
    for sku in skus:
        folder = IMAGES_DIR / sku
        if not folder.is_dir():
            missing.append(sku)
            continue
        files = [
            path
            for path in folder.iterdir()
            if path.is_file() and path.suffix.lower() in IMAGE_EXTS
        ]
        files.sort(key=lambda path: (image_index(path), path.name.lower()))
        if not files:
            missing.append(sku)
            continue
        white = [path for path in files if is_white_image(path)]
        regular = [path for path in files if not is_white_image(path)]
        products.append(Product(sku=sku, all_images=files, regular=regular, white=white))
    if missing:
        raise SystemExit("These SKUs are in input.xlsx but have no images folder:\n" + "\n".join(missing))
    return products


def progress(products: list[Product], item: str = "") -> None:
    total = sum(len(p.all_images) for p in products)
    left = sum(len(p.pending_regular()) + len(p.pending_white()) for p in products)
    last = nxt = ""
    for p in products:
        for path in p.regular + p.white:
            if output_done(p.sku, path.name):
                if not nxt:
                    last = f"{p.sku} / {path.name}"
            elif not nxt:
                nxt = f"{p.sku} / {path.name}"
    print("@@PROGRESS " + json.dumps({"done": total - left, "total": total, "item": item,
                                      "last": last, "next": nxt}), flush=True)


def describe_plan(products: list[Product]) -> None:
    log(f"SKUs in input.xlsx: {len(products)}")
    chat_number = 1
    in_chat = 0
    for product in products:
        if product.is_complete():
            log(f"SKIP {product.sku} (already saved)")
            continue
        if in_chat == 0:
            log(f"--- new chat {chat_number} ---")
        in_chat += 1
        pending = product.pending_regular()
        white_note = "then white background" if product.white else "no separate white background file"
        log(
            f"{product.sku}: upload {len(product.regular)} files, "
            f"regenerate {len(pending)}/{len(product.regular)}, {white_note}"
        )
        if in_chat >= PRODUCTS_PER_CHAT:
            in_chat = 0
            chat_number += 1


def composer(page: Page):
    box = page.locator("#prompt-textarea")
    if box.count() == 0:
        box = page.locator('div[contenteditable="true"]').last
    return box


def wait_for_composer(page: Page, timeout_s: int = 60):
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        box = composer(page)
        if box.count() and box.first.is_visible():
            return box.first
        page.wait_for_timeout(500)
    raise TimeoutError("ChatGPT message box did not appear.")


def load_state() -> dict:
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    return {}


def save_state(state: dict) -> None:
    BOT_DIR.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, indent=2), encoding="utf-8")


def main_text(page: Page) -> str:
    try:
        return page.evaluate(
            """() => {
                const main = document.querySelector("main") || document.body;
                return (main.innerText || "").replace(/\\s+/g, " ").trim();
            }"""
        )
    except Exception:
        return ""


def is_generating(page: Page) -> bool:
    try:
        return bool(
            page.evaluate(
                """() => {
                    const nodes = [...document.querySelectorAll("button, [role='button']")];
                    return nodes.some((node) => {
                        const label = ((node.getAttribute("aria-label") || "") + " " + (node.innerText || "")).toLowerCase();
                        const testid = (node.getAttribute("data-testid") || "").toLowerCase();
                        const visible = !!(node.offsetWidth || node.offsetHeight);
                        if (!visible) return false;
                        return testid.includes("stop") || label.includes("stop generating") || label.includes("stop streaming");
                    });
                }"""
            )
        )
    except Exception:
        return False


def plugin_is_ready(page: Page) -> bool:
    text = main_text(page).lower()
    return "plugin is ready" in text or "use this plugin in this chat to generate images" in text


def shot(page: Page, name: str) -> None:
    ERROR_DIR.mkdir(parents=True, exist_ok=True)
    path = ERROR_DIR / f"{time.strftime('%Y%m%d-%H%M%S')}-{name}.png"
    try:
        page.screenshot(path=str(path), full_page=True)
        log(f"Screenshot: {path}")
    except Exception as error:
        log(f"Could not save screenshot: {error}")


def ensure_project(page: Page) -> None:
    log("Opening the ChatGPT project. Log in if the window asks you to.")
    page.goto(PROJECT_URL, wait_until="domcontentloaded")
    deadline = time.time() + LOGIN_TIMEOUT_S
    while time.time() < deadline:
        url = page.url.lower()
        if "auth" in url or "login" in url:
            page.wait_for_timeout(2000)
            continue
        try:
            if composer(page).count() and composer(page).first.is_visible():
                if "g-p-6ae33e89a2188191bd61db282252ff4e" in page.url or "chatgpt.com" in url:
                    log("Project is open.")
                    return
        except Exception:
            pass
        page.wait_for_timeout(2000)
    shot(page, "login-timeout")
    raise TimeoutError("Login was not finished. Open the Chrome window, log in, then run the bot again.")


def start_new_chat(page: Page) -> None:
    log("Starting a new chat in the project.")
    page.goto(PROJECT_URL, wait_until="domcontentloaded")
    wait_for_composer(page, 90)
    page.wait_for_timeout(1500)
    if "/c/" in page.url:
        for locator in (
            page.get_by_role("link", name=re.compile(r"new chat", re.I)),
            page.get_by_role("button", name=re.compile(r"new chat", re.I)),
        ):
            if locator.count() and locator.first.is_visible():
                locator.first.click()
                page.wait_for_timeout(1500)
                break
        if "/c/" in page.url and not plugin_is_ready(page):
            page.goto(PROJECT_URL, wait_until="domcontentloaded")
            wait_for_composer(page, 60)
            page.wait_for_timeout(1500)
    if "/c/" in page.url and not plugin_is_ready(page):
        shot(page, "not-a-new-chat")
        raise RuntimeError("Could not open a blank project chat. The previous conversation is still open.")


def activate_plugin(page: Page) -> None:
    log("Typing @ and waiting for the plugin dropdown.")
    last_error = "dropdown did not appear"
    for attempt in range(2):
        box = wait_for_composer(page)
        box.click()
        page.keyboard.press("Control+A")
        page.keyboard.press("Backspace")
        box.press_sequentially("@", delay=120)
        try:
            option = page.get_by_text("Universal Ecommerce Images", exact=True)
            option.first.wait_for(state="visible", timeout=20000)
            log("Dropdown is open. Selecting Universal Ecommerce Images.")
            option.first.click()
            page.wait_for_timeout(800)
            contents = box.inner_text() + box.inner_html()
            if not PLUGIN_RE.search(contents):
                raise RuntimeError(f"Plugin was not inserted. Composer was: {box.inner_text()[:200]}")
            box.press_sequentially(" " + PLUGIN_COMMAND, delay=15)
            send_and_wait(page, expect_image=False)
            log("Plugin command sent.")
            return
        except Exception as error:
            last_error = str(error)
            log(f"Plugin select attempt {attempt + 1} failed: {last_error}")
            page.keyboard.press("Escape")
            page.wait_for_timeout(500)
    shot(page, "plugin")
    raise RuntimeError(f"Could not select the plugin. {last_error}")


def attachment_count(page: Page) -> int:
    counts = []
    for selector in (
        '[data-testid="composer-attachment"]',
        'button[aria-label*="Remove"]',
        'button[aria-label*="remove"]',
    ):
        counts.append(page.locator(selector).count())
    return max(counts) if counts else 0


def multiple_file_input(page: Page):
    inputs = page.locator('input[type="file"]')
    for index in range(inputs.count()):
        node = inputs.nth(index)
        label = (node.get_attribute("aria-label") or "").lower()
        if node.get_attribute("capture") or "photo" in label:
            continue
        if node.get_attribute("multiple") is not None:
            return node
    return None


def attach_files(page: Page, files: list[Path]) -> None:
    paths = [str(path) for path in files]
    log(f"Attaching {len(files)} file(s).")
    control = multiple_file_input(page)
    if control is not None:
        control.set_input_files(paths)
    else:
        form = page.locator("form").last
        plus = form.locator(
            'button[aria-label*="Add"], button[aria-label*="Attach"], button[data-testid*="plus"]'
        )
        if plus.count() == 0:
            plus = form.locator("button")
        plus.first.click()
        page.wait_for_timeout(400)
        control = multiple_file_input(page)
        if control is not None:
            control.set_input_files(paths)
            page.keyboard.press("Escape")
        else:
            with page.expect_file_chooser(timeout=8000) as chooser:
                page.get_by_text(re.compile(r"Add photos|Upload from computer", re.I)).last.click()
            chooser.value.set_files(paths)
    deadline = time.time() + 180
    zero_since = None
    while time.time() < deadline:
        count = attachment_count(page)
        if count >= len(files):
            log(f"Attached {count} file(s).")
            return
        send = page.locator('[data-testid="send-button"]')
        send_ready = send.count() > 0 and send.first.is_enabled()
        if count == 0 and send_ready:
            zero_since = zero_since or time.time()
            if time.time() - zero_since > 8:
                log("Upload chips were not detected. Continuing because the send button is enabled.")
                return
        else:
            zero_since = None
        if count and count < len(files):
            zero_since = None
        page.wait_for_timeout(400)
    shot(page, "upload")
    raise RuntimeError(f"Upload incomplete. Saw {attachment_count(page)} of {len(files)} files.")


def composer_text(page: Page) -> str:
    try:
        return composer(page).first.inner_text(timeout=2000).strip()
    except Exception:
        return ""


def send_button(page: Page):
    return page.locator(
        '[data-testid="send-button"], #composer-submit-button, '
        'button[data-testid="composer-submit-button"], button[aria-label*="Send" i]'
    )


def clear_composer(page: Page) -> None:
    box = wait_for_composer(page)
    for _ in range(30):
        remove = page.locator("form").last.locator('button[aria-label*="Remove" i]')
        if remove.count() == 0:
            break
        remove.first.dispatch_event("click")
        page.wait_for_timeout(500)
    box.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")


def submit_composer(page: Page) -> None:
    box = wait_for_composer(page)
    deadline = time.time() + 180
    attempt = 0
    while time.time() < deadline:
        attempt += 1
        button = send_button(page)
        if button.count() and button.last.is_visible() and button.last.is_enabled():
            button.last.click()
        else:
            box.click()
            page.keyboard.press("Enter")
        page.wait_for_timeout(2000)
        if not composer_text(page):
            log("Message sent.")
            return
        if attempt % 5 == 1:
            log("Message is still in the box (upload may still be running). Trying send again.")
    shot(page, "not-sent")
    raise RuntimeError("Could not send the message. It is still in the ChatGPT box.")


def send_and_wait(page: Page, expect_image: bool) -> str:
    before = main_text(page)
    submit_composer(page)
    reply = wait_for_reply(page, before)
    preview = " ".join(reply.split())[:300]
    if preview:
        log(f"ChatGPT: {preview}")
    return reply


def wait_for_reply(page: Page, before_text: str) -> str:
    deadline = time.time() + REPLY_TIMEOUT_S
    last_note = 0.0
    stable_since = None
    last_text = before_text
    saw_change = False
    next_check = [time.time() + NET_CHECK_S]
    while time.time() < deadline:
        check_internet(next_check)
        text = main_text(page)
        generating = is_generating(page)
        if text != before_text:
            saw_change = True
        if saw_change and not generating and text == last_text and text != before_text:
            if stable_since is None:
                stable_since = time.time()
            elif time.time() - stable_since >= 8:
                return text[len(before_text) :] if text.startswith(before_text) else text[-500:]
        else:
            stable_since = None
            last_text = text
        now = time.time()
        if now - last_note > 20:
            log("Waiting for ChatGPT...")
            last_note = now
        page.wait_for_timeout(500)
    shot(page, "reply-timeout")
    raise TimeoutError("ChatGPT did not finish a reply in time.")


def write_webp(data: bytes, dest: Path) -> None:
    if len(data) < 1024:
        raise RuntimeError("Downloaded file is too small to be an image.")
    if TRIAL:
        log(f"Trial only: received {len(data)} bytes for {dest.name}. Image was not saved.")
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    temp = dest.with_suffix(dest.suffix + ".tmp")
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        temp.write_bytes(data)
    else:
        image = Image.open(io.BytesIO(data))
        if image.mode not in ("RGB", "RGBA"):
            image = image.convert("RGBA")
        image.save(temp, format="WEBP", quality=90, method=4)
    temp.replace(dest)


def page_images(page: Page) -> list[dict]:
    return page.evaluate(
        """() => {
            const root = document.querySelector("main") || document.body;
            return [...root.querySelectorAll("img")].map((img) => {
                const box = img.getBoundingClientRect();
                return {
                    src: img.currentSrc || img.src || "",
                    alt: (img.getAttribute("alt") || "").toLowerCase(),
                    w: img.naturalWidth || 0,
                    h: img.naturalHeight || 0,
                    shown: Math.round(box.width),
                    complete: img.complete,
                };
            });
        }"""
    )


def latest_result_image(page: Page, ignore: set[str]) -> dict | None:
    best = None
    for info in page_images(page):
        src = info["src"]
        if not src or src in ignore or "generated" not in info["alt"]:
            continue
        if info["w"] < 400 or info["shown"] < 250 or not info["complete"]:
            continue
        best = info
    return best


def bytes_from_src(page: Page, src: str) -> bytes:
    if src.startswith("data:"):
        _, encoded = src.split(",", 1)
        return base64.b64decode(encoded)
    if src.startswith("blob:"):
        encoded = page.evaluate(
            """async (src) => {
                const response = await fetch(src);
                const buffer = await response.arrayBuffer();
                const bytes = new Uint8Array(buffer);
                let binary = "";
                const size = 0x8000;
                for (let index = 0; index < bytes.length; index += size) {
                    binary += String.fromCharCode(...bytes.subarray(index, index + size));
                }
                return btoa(binary);
            }""",
            src,
        )
        return base64.b64decode(encoded)
    response = page.request.get(src)
    if not response.ok:
        raise RuntimeError(f"Image download failed ({response.status}) for {src[:120]}")
    return response.body()


def limit_message(page: Page, before_text: str) -> str | None:
    """ChatGPT's 'you hit the limit' reply (text instead of an image), if it is on the page."""
    if is_generating(page):
        return None
    text = main_text(page)
    new = text[len(before_text):] if text.startswith(before_text) else text[-1500:]
    match = LIMIT_RE.search(new)
    if not match:
        return None
    return new[max(0, match.start() - 150): match.end() + 200].strip()


def wait_and_save_result(page: Page, ignore: set[str], dest: Path, before_text: str | None = None) -> None:
    deadline = time.time() + IMAGE_TIMEOUT_S
    last_src = None
    stable_since = None
    last_note = 0.0
    next_check = [time.time() + NET_CHECK_S]
    while time.time() < deadline:
        check_internet(next_check)
        info = latest_result_image(page, ignore)
        src = info["src"] if info else None
        if not src and before_text is not None:
            limit = limit_message(page, before_text)
            if limit:
                raise LimitReached(limit)
        if src and src == last_src and not is_generating(page):
            stable_since = stable_since or time.time()
            if time.time() - stable_since >= 6:
                write_webp(bytes_from_src(page, src), dest)
                if not TRIAL:
                    log(f"Saved {dest} ({info['w']}x{info['h']})")
                return
        else:
            stable_since = None
            last_src = src
        if time.time() - last_note > 20:
            log("Waiting for the edited image...")
            last_note = time.time()
        page.wait_for_timeout(1000)
    shot(page, "no-image")
    raise TimeoutError(f"No edited image appeared for {dest.name}. Stopping so the image is not sent twice.")


def send_files_and_text(page: Page, files: list[Path], text: str) -> None:
    box = wait_for_composer(page)
    clear_composer(page)
    attach_files(page, files)
    box.click()
    box.press_sequentially(text, delay=12)
    submit_composer(page)


def run_image_step(page: Page, state: dict, path: Path, text: str, dest: Path) -> None:
    ignore = {info["src"] for info in page_images(page)}
    before = main_text(page)
    log(f"Sending {path.name} as {text!r}")
    send_files_and_text(page, [path], text)
    state["pending_file"] = path.name
    save_state(state)
    try:
        wait_and_save_result(page, ignore, dest, before)
    except BaseException:
        # no image was saved for this file: the next run must send it again, not collect an older image
        state["pending_file"] = None
        save_state(state)
        raise
    state["pending_file"] = None
    save_state(state)
    progress(PRODUCTS, path.name)


PRODUCTS: list[Product] = []


def process_product(page: Page, state: dict, product: Product) -> None:
    if state.get("sku") == product.sku and state.get("intro_sent"):
        log(f"Product {product.sku}: images were already uploaded in this chat. Continuing.")
        pending_file = state.get("pending_file")
        if pending_file and not output_done(product.sku, pending_file):
            # the newest image in the chat may belong to an earlier file, so never collect it blindly
            log(f"{pending_file} was not saved before the bot stopped. It will be sent again.")
        state["pending_file"] = None
        save_state(state)
    else:
        first_in_chat = state.get("products_in_chat", 0) == 0
        intro = FIRST_PRODUCT_TEXT if first_in_chat else NEXT_PRODUCT_TEXT
        log(f"Product {product.sku}: {intro}")
        before = main_text(page)
        send_files_and_text(page, product.regular, intro)
        state.update(sku=product.sku, intro_sent=True, pending_file=None)
        state["products_in_chat"] = state.get("products_in_chat", 0) + 1
        state["chat_url"] = page.url
        save_state(state)
        wait_for_reply(page, before)
    for index, path in product.pending_regular():
        run_image_step(page, state, path, f"image {index}", output_path(product.sku, path.name))
    if not product.white:
        log(f"{product.sku} has no white-background image. Skipping that step.")
        return
    for path in product.pending_white():
        run_image_step(page, state, path, WHITE_COMMAND, output_path(product.sku, path.name))


def run(dry_run: bool, only_sku: str | None = None) -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    skus = read_skus(INPUT_FILE)
    if only_sku:
        wanted = only_sku.strip()
        skus = [sku for sku in skus if sku.lower() == wanted.lower()]
        if not skus:
            raise SystemExit(f"SKU {wanted} is not in input.xlsx")
    elif TRIAL:
        skus = skus[:1]
    if TRIAL:
        log(f"Trial: only {skus[0]}. Every image for that product will be generated and none will be saved.")
    products = load_products(skus)
    PRODUCTS[:] = products
    describe_plan(products)
    progress(products)
    if dry_run:
        log("Dry run only. Browser was not opened.")
        return
    if all(product.is_complete() for product in products):
        log("Every input SKU is already saved in the output folder.")
        return

    while True:
        wait_for_internet()
        try:
            run_browser(products)
            return
        except Exception as error:
            if isinstance(error, NetworkLost) or not internet_ok():
                log(f"Network problem: {(str(error).strip().splitlines() or [type(error).__name__])[0][:200]}")
                wait_for_internet()
                log("Continuing with the next unfinished image.")
                continue
            if browser_closed(error):
                stop_run("The ChatGPT Chrome window was closed. Click Resume to continue with the next unfinished image.")
            raise


def run_browser(products: list[Product]) -> None:
    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            str(PROFILE_DIR),
            channel="chrome",
            headless=False,
            ignore_default_args=["--enable-automation"],
            args=[
                "--disable-blink-features=AutomationControlled",
                "--start-maximized",
                "--window-position=0,0",
            ],
            no_viewport=True,
            accept_downloads=True,
        )
        page = context.pages[0] if context.pages else context.new_page()
        page.set_default_timeout(30000)
        try:
            ensure_project(page)
            state = load_state()
            if state.get("chat_url"):
                log(f"Continuing the saved chat: {state['chat_url']}")
                page.goto(state["chat_url"], wait_until="domcontentloaded")
                wait_for_composer(page, 60)
                page.wait_for_timeout(5000)
            for product in products:
                if product.is_complete():
                    continue
                resuming = state.get("sku") == product.sku and state.get("intro_sent")
                if not resuming and (
                    not state.get("chat_url") or state.get("products_in_chat", 0) >= PRODUCTS_PER_CHAT
                ):
                    start_new_chat(page)
                    activate_plugin(page)
                    state = {"chat_url": page.url, "products_in_chat": 0}
                    save_state(state)
                process_product(page, state, product)
                if TRIAL:
                    log(f"Trial finished {product.sku}. No images were saved.")
                    return
            log("Finished every SKU in input.xlsx.")
        except LimitReached as limit:
            left = sum(len(p.pending_regular()) + len(p.pending_white()) for p in products)
            log(f"ChatGPT LIMIT reached. {left} images left. Run the bot again after the limit resets.")
            log(f"ChatGPT said: {' '.join(str(limit).split())[:400]}")
            print("@@STATUS " + json.dumps({"state": "limit", "until": None,
                                            "message": " ".join(str(limit).split())[:400]}), flush=True)
            raise SystemExit(LIMIT_EXIT_CODE)
        except Exception as error:
            if not isinstance(error, NetworkLost) and not browser_closed(error):
                shot(page, "crash")
                log(traceback.format_exc())
            raise
        finally:
            try:
                context.close()
            except Exception:
                pass


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true", help="Print the SKU plan and do not open Chrome.")
    parser.add_argument("--trial", action="store_true", help="Generate one product and do not save images.")
    parser.add_argument("--sku", help="Process only this SKU.")
    args = parser.parse_args()
    global TRIAL
    TRIAL = args.trial
    run(dry_run=args.dry_run, only_sku=args.sku)


if __name__ == "__main__":
    main()
