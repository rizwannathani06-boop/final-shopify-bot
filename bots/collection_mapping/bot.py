"""Set the collection map with Claude Desktop.

Opens the Claude Desktop project "Shopify collection mapping", pastes "please set the collection map",
presses Enter and waits until Claude's reply says done.
"""
import ctypes
import json
import os
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT / "bots" / "3_seo_creation"))
import desktop_chat as dc  # noqa: E402
from desktop_chat import DesktopChat, DesktopClosed  # noqa: E402

dc.OCR_SCRIPT = ROOT / "bots" / "collections_create" / "claude_ocr.ps1"  # reads the window above 100% display scaling

PROJECT = "Shopify collection mapping"
MESSAGE = "please set the collection map"
WORK = Path(os.environ.get("BOT_WORK_DIR") or ROOT / "collections" / "collection_mapping")
LOG_FILE = WORK / "bot_log.txt"
STOP_EXIT_CODE = 4
TIMEOUT = 60 * 60
DONE_LINE = re.compile(r"\W*done\W*", re.I)  # Claude was told to reply with only the word done
CLOSE_FILE = re.compile(r"\.xlsx\b.*\b(band kar|close)", re.I)


def log(message):
    WORK.mkdir(parents=True, exist_ok=True)
    line = f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {message}"
    print(line, flush=True)
    with LOG_FILE.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")


def stop_run(reason):
    log(f"STOPPED: {reason}")
    print("@@STATUS " + json.dumps({"state": "stopped", "until": None, "message": reason}), flush=True)
    raise SystemExit(STOP_EXIT_CODE)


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


class Claude:
    def __init__(self):
        self.chat = DesktopChat(WORK / "claude_unused.md", log)

    def lines(self):
        return self.chat.ocr(self.chat.focus())

    def open_project(self):
        hwnd = self.chat.chat_mode()  # Claude Desktop can be on the Code tab, which has no Projects item
        chord(0x1B)  # Esc, after the switch: in the Code area it stops what Claude is doing there
        rect = dc.wintypes.RECT()
        dc.user32.GetWindowRect(hwnd, ctypes.byref(rect))
        top = rect.top + (rect.bottom - rect.top) // 6
        side = rect.left + (rect.right - rect.left) // 4
        want = dc._norm(PROJECT)
        # the pinned sidebar item does not open the project; its card on the Projects page does
        projects = next((l for l in self.chat.ocr(hwnd) if dc._norm(l[2]) == "projects" and l[0] < side), None)
        if not projects:
            raise RuntimeError("the Projects item was not found in the Claude sidebar")
        self.chat._click_line(projects)
        time.sleep(3)
        item = next((l for l in self.lines() if dc._norm(l[2]) == want and l[0] > side), None)
        if not item:
            raise RuntimeError(f"the project {PROJECT} was not found on the Claude Projects page")
        self.chat._click_line(item)
        time.sleep(4)
        if not any(dc._norm(PROJECT) == dc._norm(l[2]) and l[1] < top for l in self.lines()):
            raise RuntimeError(f"the project {PROJECT} did not open")
        log(f"Claude project {PROJECT} is open")

    def message_box(self, timeout=30):
        """The box of a new project chat (How can I help) or of an open chat (Reply...)."""
        deadline = time.time() + timeout
        while True:
            for line in self.lines():
                text = dc._norm(line[2])
                if ("claudeaquestion" in text or "howcanihelp" in text or text.startswith("reply")
                        or text.startswith("newsession") or text.startswith("newchat")):
                    return line
            if time.time() >= deadline:
                raise RuntimeError("the Claude message box was not found")
            time.sleep(3)

    def copy_chat(self, box):
        scale = self.chat._scale(self.chat.focus())  # another window in front would be copied instead
        dc._set_clipboard("")
        self.chat._click(box[0] - int(40 * scale), box[1] - int(70 * scale))
        chord(0x11, 0x41)  # Ctrl+A
        chord(0x11, 0x43)  # Ctrl+C
        time.sleep(0.8)
        return get_clipboard().replace("\r", "")

    def send(self):
        """Paste the message. Returns how often it was in the chat before, so an older done is not read."""
        self.open_project()
        box = self.message_box()
        before = self.copy_chat(box).lower().count(MESSAGE)
        self.chat._click_line(box)
        self.chat._paste(MESSAGE)
        log(f"sent to Claude: {MESSAGE}")
        return before

    def wait_done(self, before):
        time.sleep(10)
        box = self.message_box(60)
        start, last, note = time.time(), None, time.time() + 60
        while time.time() - start < TIMEOUT:
            text = self.copy_chat(box)
            lower = text.lower()
            at = lower.rfind(MESSAGE) if lower.count(MESSAGE) > before else -1
            reply = text[at + len(MESSAGE):] if at >= 0 else ""
            (WORK / "debug" / "last_copy.txt").write_text(text, encoding="utf-8")
            lines = [l.strip() for l in reply.splitlines() if l.strip()]
            if reply and reply == last:
                if any(DONE_LINE.fullmatch(l) for l in lines):
                    log(f"Claude replied done after {int(time.time() - start)}s")
                    return
                said = next((l for l in lines if CLOSE_FILE.search(l)), None)
                if said:
                    stop_run(f"Claude asked to close the Excel file: {said}")
            last = reply
            if time.time() >= note:
                log(f"still waiting for Claude to reply done ({int(time.time() - start)}s so far)")
                note += 60
            time.sleep(8)
        raise TimeoutError(f"Claude did not reply done in {TIMEOUT // 60} minutes")


def main():
    (WORK / "debug").mkdir(parents=True, exist_ok=True)
    print("@@PROGRESS " + json.dumps({"done": 0, "total": 1, "item": PROJECT}), flush=True)
    claude = Claude()
    for attempt in range(1, 4):
        try:
            before = claude.send()
            break
        except RuntimeError as error:
            log(f"Claude attempt {attempt}/3 failed: {error}")
            claude.chat._shot(f"claude_fail_{attempt}")
            if attempt == 3:
                stop_run(f"Claude Desktop could not be used ({error}). Click Run to try again.")
            time.sleep(3)
    try:
        claude.wait_done(before)
    except TimeoutError as error:
        stop_run(str(error))
    print("@@PROGRESS " + json.dumps({"done": 1, "total": 1, "item": PROJECT}), flush=True)
    log("Collection map is set.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except DesktopClosed:
        stop_run("The Claude Desktop window was closed. Open Claude Desktop, then click Run.")
    except Exception as error:
        log(f"ERROR: {error}")
        raise
