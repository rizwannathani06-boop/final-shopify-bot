"""Drive the open Claude Desktop chat: paste a message and read Claude's answer from the reply file.

Claude Desktop does not let other programs read its chat, so every message asks Claude to save its whole
answer (the same markdown the copy button gives) into REPLY_FILE inside the allowed job folder.
"""
import ctypes
import hashlib
import re
import subprocess
import time
from ctypes import wintypes
from pathlib import Path

APP_ID = "Claude_pzs8sxrjxfjjc!Claude"  # Store app id of Claude Desktop (Get-StartApps)
OCR_SCRIPT = Path(__file__).with_name("claude_ocr.ps1")


def _norm(text):
    return re.sub(r"[^a-z0-9&+]", "", text.lower())


def _letters(text):
    """OCR-safe: drops &, spaces, punctuation so 'P&P' and 'P P' both match."""
    return re.sub(r"[^a-z0-9]", "", text.lower())

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)

try:
    ctypes.WinDLL("shcore").SetProcessDpiAwareness(2)  # window rect and mouse use the same real pixels
except Exception:
    pass

user32.GetForegroundWindow.restype = wintypes.HWND
user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
user32.SetForegroundWindow.argtypes = [wintypes.HWND]
user32.IsIconic.argtypes = [wintypes.HWND]
user32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]
user32.BringWindowToTop.argtypes = [wintypes.HWND]
user32.GetDC.argtypes = [wintypes.HWND]
user32.GetDC.restype = wintypes.HDC
user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
gdi32.GetPixel.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int]
gdi32.GetPixel.restype = ctypes.c_long
user32.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
user32.OpenClipboard.argtypes = [wintypes.HWND]
user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
user32.SetClipboardData.restype = wintypes.HANDLE
kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                                ctypes.POINTER(wintypes.DWORD)]
try:
    user32.GetDpiForWindow.argtypes = [wintypes.HWND]
except AttributeError:
    pass

VK_CONTROL, VK_RETURN, VK_MENU, VK_V = 0x11, 0x0D, 0x12, 0x56
KEYUP = 0x0002
MOUSE_DOWN, MOUSE_UP = 0x0002, 0x0004
SW_RESTORE, SW_MAXIMIZE = 9, 3
CF_UNICODETEXT, GMEM_MOVEABLE = 13, 0x0002


class DesktopClosed(Exception):
    pass


def _process_name(hwnd):
    pid = wintypes.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    handle = kernel32.OpenProcess(0x1000, False, pid.value)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return ""
    try:
        size = wintypes.DWORD(512)
        buf = ctypes.create_unicode_buffer(512)
        if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return Path(buf.value).name.lower()
        return ""
    finally:
        kernel32.CloseHandle(handle)


def _window_title(hwnd):
    n = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.GetWindowTextW(hwnd, buf, n + 1)
    return buf.value or ""


def _is_claude_window(hwnd):
    """True for the main Claude Desktop window (title is 'Claude' or '… — Claude')."""
    if _process_name(hwnd) != "claude.exe":
        return False
    title = _window_title(hwnd)
    return bool(title) and "claude" in title.lower()


def find_window(visible_only=True):
    found = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def each(hwnd, _):
        if visible_only and not user32.IsWindowVisible(hwnd):
            return True
        if _is_claude_window(hwnd):
            found.append(hwnd)
        return True

    user32.EnumWindows(each, 0)
    return found[0] if found else None


def find_titled(title):
    found = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def each(hwnd, _):
        if user32.IsWindowVisible(hwnd):
            n = user32.GetWindowTextLengthW(hwnd)
            buf = ctypes.create_unicode_buffer(n + 1)
            user32.GetWindowTextW(hwnd, buf, n + 1)
            if buf.value == title:
                found.append(hwnd)
        return True

    user32.EnumWindows(each, 0)
    return found[0] if found else None


def _has_text(x1, x2, y):
    """True when any dark (text) pixel is on screen row y between x1 and x2."""
    dc = user32.GetDC(None)
    try:
        for x in range(x1, x2, 2):
            for dy in (-3, 0, 3):
                c = gdi32.GetPixel(dc, x, y + dy)
                if c != -1 and max(c & 0xFF, (c >> 8) & 0xFF, (c >> 16) & 0xFF) < 140:
                    return True
        return False
    finally:
        user32.ReleaseDC(None, dc)


def _key(vk, up=False):
    user32.keybd_event(vk, 0, KEYUP if up else 0, 0)


def _set_clipboard(text):
    data = ctypes.create_unicode_buffer(text)
    size = ctypes.sizeof(data)
    for _ in range(10):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.2)
    else:
        raise RuntimeError("the Windows clipboard is busy")
    try:
        user32.EmptyClipboard()
        mem = kernel32.GlobalAlloc(GMEM_MOVEABLE, size)
        ptr = kernel32.GlobalLock(mem)
        ctypes.memmove(ptr, data, size)
        kernel32.GlobalUnlock(mem)
        if not user32.SetClipboardData(CF_UNICODETEXT, mem):
            raise RuntimeError("could not put the message on the clipboard")
    finally:
        user32.CloseClipboard()


def md_blocks(text):
    """Markdown answer -> the same blocks the Chrome page reader made (text / table / pre)."""
    lines = text.splitlines()
    sep = re.compile(r"^\|[\s|:-]+\|?\s*$")
    blocks, i = [], 0
    while i < len(lines):
        line = lines[i]
        if line.lstrip().startswith("```"):
            i += 1
            buf = []
            while i < len(lines) and not lines[i].lstrip().startswith("```"):
                buf.append(lines[i])
                i += 1
            blocks.append({"t": "pre", "text": "\n".join(buf)})
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and sep.match(lines[i + 1]):
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                if not sep.match(lines[i]):
                    cells = re.split(r"(?<!\\)\|", lines[i].strip().strip("|"))
                    rows.append([c.replace("\\|", "|").strip().strip("`").strip("*").strip() for c in cells])
                i += 1
            blocks.append({"t": "table", "rows": rows})
            continue
        clean = line.strip().lstrip("#").strip().strip("*").strip()
        if clean:
            blocks.append({"t": "text", "text": clean})
        i += 1
    return blocks


class DesktopChat:
    """Stands in for the Chrome page: send() pastes into Claude Desktop, read() parses the reply file."""

    def __init__(self, reply_file, log, settle=8):
        self.reply_file = Path(reply_file)
        self.log = log
        self.settle = settle
        self.count, self._hash, self._changed = 0, None, 0.0
        if self.reply_file.is_file():
            self._hash = self._digest()
            self.count = 1  # an answer saved before this run
        self.window()

    @property
    def url(self):
        return "Claude Desktop"

    def window(self):
        hwnd = find_window()
        if not hwnd:
            hwnd = self._reopen()
        if not hwnd:
            raise DesktopClosed("Claude Desktop window was closed")
        return hwnd

    def _reopen(self):
        """Show a running Claude window, or launch it from the tray if the window is gone."""
        self.log("  Claude Desktop window is not open - opening Claude Desktop again")
        hwnd = find_window(visible_only=False)
        if hwnd:
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, SW_RESTORE)
            user32.ShowWindow(hwnd, SW_MAXIMIZE)
            time.sleep(1)
            hwnd = find_window()
            if hwnd:
                self.log("  Claude Desktop is open again (it shows the last chat that was open)")
                return hwnd
        subprocess.Popen(["explorer.exe", f"shell:AppsFolder\\{APP_ID}"])
        for _ in range(60):
            time.sleep(1)
            hwnd = find_window()
            if hwnd:
                time.sleep(3)
                self.log("  Claude Desktop is open again (it shows the last chat that was open)")
                return hwnd
        return None

    def _digest(self):
        """Changes when Claude saves the file again, also when the answer is word for word the same."""
        try:
            return hashlib.md5(self.reply_file.read_bytes()).hexdigest(), self.reply_file.stat().st_mtime_ns
        except OSError:
            return None

    def focus(self):
        hwnd = self.window()
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, SW_RESTORE)
        user32.ShowWindow(hwnd, SW_MAXIMIZE)
        for _ in range(5):
            if user32.GetForegroundWindow() == hwnd:
                return hwnd
            # borrow the input of the window in front, so Windows lets this window come forward
            # (an Alt tap would open Claude's File menu and eat the next keys)
            front = user32.GetForegroundWindow()
            mine = kernel32.GetCurrentThreadId()
            theirs = user32.GetWindowThreadProcessId(front, None) if front else 0
            if theirs and theirs != mine:
                user32.AttachThreadInput(mine, theirs, True)
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            if theirs and theirs != mine:
                user32.AttachThreadInput(mine, theirs, False)
            time.sleep(0.5)
        if user32.GetForegroundWindow() == hwnd:
            return hwnd
        raise RuntimeError("could not bring Claude Desktop to the front")

    def _scale(self, hwnd):
        """1.0 at the 150% Windows scale the click positions were measured on."""
        try:
            return user32.GetDpiForWindow(hwnd) / 144
        except Exception:
            return 1.0

    def _click(self, x, y):
        user32.SetCursorPos(x, y)
        time.sleep(0.2)
        user32.mouse_event(MOUSE_DOWN, 0, 0, 0, 0)
        user32.mouse_event(MOUSE_UP, 0, 0, 0, 0)
        time.sleep(0.6)

    def _paste(self, text, enter=True):
        _set_clipboard(text)
        _key(VK_CONTROL)
        _key(VK_V)
        _key(VK_V, up=True)
        _key(VK_CONTROL, up=True)
        time.sleep(1)
        if enter:
            _key(VK_RETURN)
            _key(VK_RETURN, up=True)
            time.sleep(1)

    def _client(self, hwnd, x, y):
        """Point in the window's client area (layout measured on a maximized 1920x1080 window)."""
        origin = wintypes.POINT(0, 0)
        user32.ClientToScreen(hwnd, ctypes.byref(origin))
        s = self._scale(hwnd)
        return origin.x + int(x * s), origin.y + int(y * s)

    def _shot(self, name):
        """Save a picture of the screen next to the reply file, to see what Claude Desktop showed."""
        try:
            from PIL import ImageGrab
            path = self.reply_file.parent / "debug" / f"{name}_{int(time.time())}.png"
            path.parent.mkdir(exist_ok=True)
            ImageGrab.grab().save(path)
            self.log(f"  screenshot saved: {path.name}")
        except Exception as e:
            self.log(f"  screenshot failed: {e}")

    def ocr(self, hwnd):
        """Text lines Windows OCR reads in the Claude window: [(screen x, screen y, text)] of each line's start."""
        png = self.reply_file.parent / "debug" / "claude_ocr.png"
        png.parent.mkdir(exist_ok=True)
        out = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(OCR_SCRIPT),
                              "-Hwnd", str(hwnd), "-Png", str(png)],
                             capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60).stdout
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        lines = []
        for row in out.splitlines():
            parts = row.split("\t", 2)
            if len(parts) == 3 and parts[0].lstrip("-").isdigit() and parts[1].lstrip("-").isdigit():
                lines.append((rect.left + int(parts[0]), rect.top + int(parts[1]), parts[2].strip()))
        return lines

    def chat_mode(self):
        """Switch Claude Desktop from the Code area to the Chat area (speech bubble left of </> at the top left)."""
        hwnd = self.focus()
        for _ in range(4):
            self._click(*self._client(hwnd, 342, 32))
            time.sleep(2)
            seen = {_norm(l[2]) for l in self.ocr(hwnd)}
            # only the Chat sidebar has Artifacts (newer versions: Your library / Explore)
            if seen & {"artifacts", "yourlibrary", "explore", "explorebeta"}:
                self.log("  Claude Desktop is in the Chat area")
                return hwnd
            if not seen & {"more", "pinned", "newsession", "projects", "search", "plugins", "customize"}:
                # nothing of a sidebar: it is closed, and the Chat / Code switch is in it
                self.log("  the Claude sidebar is closed, opening it")
                self._click(*self._client(hwnd, 87, 33))
                time.sleep(1.5)
        raise RuntimeError("Claude Desktop did not switch to the Chat area")

    def _click_line(self, line):
        self._click(line[0] + int(20 * self._scale(self.window())), line[1] + int(8 * self._scale(self.window())))

    def _menu_folders(self, hwnd, chip):
        """Open the folder button under the message box and read the folders listed in its menu."""
        self._click_line(chip)
        menu = []
        for _ in range(3):  # the menu can take a moment to show; its last item is always "Add folder"
            time.sleep(1.5)
            menu = [l for l in self.ocr(hwnd) if l[1] > chip[1]]
            if any(_norm(l[2]) == "addfolder" for l in menu):
                break
        return menu

    def _on_home_page(self, lines):
        """Claude's New / 'How can I help you today?' screen — not a project chat."""
        blob = "".join(_letters(l[2]) for l in lines)
        return (("howcan" in blob and "today" in blob) or "moonlit" in blob
                or "projectorfolder" in blob or "+new" in "".join(_norm(l[2]) for l in lines))

    def _find_new_session(self, lines, project):
        want = _norm(f"New session in {project}")
        for line in lines:
            n = _norm(line[2])
            if want in n or (n.startswith("newsession") and _norm(project) in n):
                return line
        if want in "".join(_norm(l[2]) for l in lines):
            return next((l for l in lines if "newsession" in _norm(l[2])), None)
        return None

    def _in_project_chat(self, hwnd, lines, project):
        """True only inside a real project chat, not the home page (sidebar still lists the project)."""
        if self._find_new_session(lines, project) or self._on_home_page(lines):
            return False
        want = _letters(project)
        title = _letters(_window_title(hwnd))
        if want in title and title not in (want, "claude"):
            return True
        for line in lines:
            n = _letters(line[2])
            if want in n and n != want:
                return True
        return False

    def in_project_chat(self, project):
        try:
            hwnd = self.window()
            return self._in_project_chat(hwnd, self.ocr(hwnd), project)
        except Exception:
            return False

    def _click_composer(self, hwnd):
        """Click the message box: home 'How can I help you today?' or in-chat Reply."""
        lines = self.ocr(hwnd)
        for line in lines:
            n = _letters(line[2])
            if "howcan" in n and "today" in n:
                self._click_line(line)
                return
        for line in lines:
            n = _norm(line[2])
            if n in ("reply", "+reply"):
                self._click_line(line)
                return
        self._click(*self._reply_box(hwnd))

    def _sidebar_project(self, lines, project, hwnd, side_only=True):
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        in_side = lambda l: l[0] < rect.left + (rect.right - rect.left) // 4
        want = _letters(project)
        hits = [l for l in lines if (in_side(l) or not side_only)
                and (want in _letters(l[2]) or "websiteecommerce" in _letters(l[2]))]
        if not hits:
            return None
        hits.sort(key=lambda l: len(_letters(l[2])))
        return hits[0]

    def _click_existing_seo_chat(self, lines, hwnd):
        """Home page still lists the last SEO chat under the project — open it instead of sending into New."""
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        in_side = lambda l: l[0] < rect.left + (rect.right - rect.left) // 4
        for line in lines:
            n = _letters(line[2])
            if in_side(line) and ("seoproductcolumns" in n or ("shopifyseo" in n and "column" in n)):
                self.log("  opening the existing Shopify SEO product columns chat")
                self._click_line(line)
                time.sleep(3)
                return True
        return False

    def _reuse_open_chat(self, hwnd, project):
        self.log(f"  reusing the open chat in {project} (already in a session)")
        self._click_composer(hwnd)
        return False

    def new_chat(self, project, folder, tries=3):
        """Open a new project session, or reuse the open chat. True = new session, False = reused."""
        hwnd = self.focus()
        lines = self.ocr(hwnd)
        if self._click_existing_seo_chat(lines, hwnd):
            hwnd = self.focus()
            lines = self.ocr(hwnd)
        if self._in_project_chat(hwnd, lines, project):
            return self._reuse_open_chat(hwnd, project)
        for attempt in range(1, tries + 1):
            try:
                return self._new_chat_once(project, folder)
            except RuntimeError as e:
                self.log(f"  new chat attempt {attempt}/{tries} failed: {e}")
                self._shot(f"new_chat_fail_{attempt}")
                for _ in range(2):
                    _key(0x1B)
                    _key(0x1B, up=True)
                    time.sleep(0.5)
                try:
                    hwnd = self.focus()
                    lines = self.ocr(hwnd)
                except Exception:
                    continue
                if self._in_project_chat(hwnd, lines, project):
                    self.log(f"  could not open a new session; continuing in the open {project} chat")
                    return self._reuse_open_chat(hwnd, project)
        try:
            hwnd = self.focus()
            self.log(f"  could not open a new session; sending in the open {project} chat")
            return self._reuse_open_chat(hwnd, project)
        except Exception:
            pass
        raise RuntimeError(f"a new chat with the job folder could not be opened after {tries} tries - "
                           "nothing was sent")

    def _clear_draft(self, hwnd, project, lines, new_session):
        """An unsent prompt left in the project page's message box hides 'New session in <project>':
        when the page heading shows with text under it, empty the box and look again."""
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        content = lambda l: l[0] > rect.left + (rect.right - rect.left) // 6  # the sidebar items start far left
        heading = next((l for l in lines if _norm(l[2]) == _norm(project) and content(l)
                        and l[1] > rect.top + 60 * self._scale(hwnd)), None)
        draft = [l for l in lines if heading and content(l) and l[1] > heading[1] and len(l[2]) > 20]
        if not draft:
            return None, lines
        self.log("  the project page has an unsent message in its box - clearing it")
        self._click_line(draft[0])
        time.sleep(0.5)
        _key(VK_CONTROL)
        _key(0x41)  # A
        _key(0x41, up=True)
        _key(VK_CONTROL, up=True)
        _key(0x2E)  # Delete
        _key(0x2E, up=True)
        time.sleep(1.5)
        lines = self.ocr(hwnd)
        return new_session(lines), lines

    def _new_chat_once(self, project, folder):
        hwnd = self.focus()
        for _ in range(2):  # close a search box or menu left open
            _key(0x1B)
            _key(0x1B, up=True)
            time.sleep(0.5)
        new_session = lambda ls: self._find_new_session(ls, project)
        lines = self.ocr(hwnd)
        if self._click_existing_seo_chat(lines, hwnd):
            hwnd = self.focus()
            lines = self.ocr(hwnd)
        if self._in_project_chat(hwnd, lines, project):
            self.log(f"  reusing the open chat in {project} (already in a session)")
            self._click_composer(hwnd)
            return False
        box = new_session(lines)
        if not box:  # open the project from the sidebar; its page has the "New session in <project>" box
            rect = wintypes.RECT()
            user32.GetWindowRect(hwnd, ctypes.byref(rect))
            in_side = lambda l: l[0] < rect.left + (rect.right - rect.left) // 4
            find = lambda ls, name, side=True: next((l for l in ls if _norm(l[2]) == _norm(name)
                                                     and (in_side(l) or not side)), None)
            side = self._sidebar_project(lines, project, hwnd)
            pinned = find(lines, "Pinned")
            if not side and pinned:  # a collapsed "Pinned" list hides the pinned project
                self._click_line(pinned)
                time.sleep(1.5)
                lines = self.ocr(hwnd)
                side = self._sidebar_project(lines, project, hwnd)
            if not side and find(lines, "Projects"):  # the Projects page lists every project
                self._click_line(find(lines, "Projects"))
                time.sleep(3)
                lines = self.ocr(hwnd)
                side = self._sidebar_project(lines, project, hwnd, side_only=False)
            if not side:
                raise RuntimeError(f"the project {project} was not found in the Claude sidebar or Projects page")
            self._click_line(side)
            time.sleep(4)
            lines = self.ocr(hwnd)
            box = new_session(lines)
        if not box:
            # sidebar click stays on the open chat; the top breadcrumb opens the project page
            rect = wintypes.RECT()
            user32.GetWindowRect(hwnd, ctypes.byref(rect))
            scale = self._scale(hwnd)
            crumb = next((l for l in lines if _norm(project) in _norm(l[2])
                          and l[1] < rect.top + int(90 * scale)
                          and l[0] > rect.left + (rect.right - rect.left) // 6), None)
            if crumb:
                self.log(f"  opening the {project} project page from the chat title")
                self._click_line(crumb)
                time.sleep(4)
                lines = self.ocr(hwnd)
                box = new_session(lines)
        if not box:
            box, lines = self._clear_draft(hwnd, project, lines, new_session)
        if not box and self._click_existing_seo_chat(lines, hwnd):
            hwnd = self.focus()
            lines = self.ocr(hwnd)
        if not box and self._in_project_chat(hwnd, lines, project):
            self.log(f"  reusing the open chat in {project} (project page did not open)")
            self._click_composer(hwnd)
            return False
        if not box:
            raise RuntimeError(f"the project page of {project} did not open "
                               f"(no 'New session in {project}' on screen)")
        self.log(f"  verified: the new chat is in the project {project}")
        # the button under the message box reads "Add folder", or "<project> + 1" once a folder is attached
        chip = next((l for l in lines if l[1] > box[1] and (_norm(l[2]).startswith("addfolder")
                     or re.search(r"\+\s*\d", l[2]))), None)
        if not chip:
            raise RuntimeError("the folder button under the message box was not found")
        menu = self._menu_folders(hwnd, chip)
        if any(_norm(folder.name) in _norm(l[2]) for l in menu):
            _key(0x1B)
            _key(0x1B, up=True)
            self.log(f"  verified: the job folder {folder.name} is already attached")
            time.sleep(1)
            self._click_line(box)
            return True
        item = next((l for l in menu if _norm(l[2]) == "addfolder"), None)
        if not item:
            raise RuntimeError("the 'Add folder' item was not found in the folder menu")
        self._click_line(item)
        dialog = None
        for _ in range(20):
            dialog = find_titled("Add folders to this session")
            if dialog:
                break
            time.sleep(0.5)
        if not dialog:
            _key(0x1B)
            _key(0x1B, up=True)
            raise RuntimeError("the Add folder window of Claude Desktop did not open")
        time.sleep(1)
        self._paste(str(folder))  # Enter opens the folder
        time.sleep(2)
        _key(VK_RETURN)  # Enter again picks it
        _key(VK_RETURN, up=True)
        for _ in range(20):
            if not find_titled("Add folders to this session"):
                break
            time.sleep(0.5)
        else:
            raise RuntimeError("the job folder could not be picked in Claude Desktop")
        time.sleep(2)
        hwnd = self.focus()
        lines = self.ocr(hwnd)
        chip = next((l for l in lines if l[1] > box[1] and re.search(r"\+\s*\d", l[2])), None)
        menu = self._menu_folders(hwnd, chip) if chip else []
        _key(0x1B)
        _key(0x1B, up=True)
        if not any(_norm(folder.name) in _norm(l[2]) for l in menu):
            raise RuntimeError(f"the folder window closed but {folder.name} is not listed as attached")
        self.log(f"  verified: the job folder {folder.name} is attached")
        time.sleep(1)
        self._click_line(box)  # "New session in <project>" message box
        return True

    def _reply_box(self, hwnd):
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        x = rect.left + int((rect.right - rect.left) * 0.61)
        y = rect.bottom - int(104 * self._scale(hwnd))  # the Reply box sits above the model line at the bottom
        return x, y

    def _chat_tail(self, hwnd):
        """Last lines OCR reads right of the sidebar. They stay the same when a message never reached Claude."""
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        left = rect.left + (rect.right - rect.left) // 6
        try:
            lines = sorted((l for l in self.ocr(hwnd) if l[0] > left), key=lambda l: l[1])
        except Exception:
            return ()
        return tuple(l[2] for l in lines[-4:])

    def send(self, text, click=True):
        hwnd = self.focus()
        before = self._chat_tail(hwnd) if click else ()
        if click:
            self._click_composer(hwnd)
        self._paste(text)
        if not before:
            return
        for retry in ("enter", "paste"):
            time.sleep(1)
            if self._chat_tail(hwnd) != before:
                return
            hwnd = self.focus()
            self._click_composer(hwnd)
            if retry == "enter":
                self.log("  Claude's chat did not change after sending - pressing Enter again")
                _key(VK_RETURN)
                _key(VK_RETURN, up=True)
                time.sleep(1)
            else:
                self.log("  the message did not reach Claude - pasting it again")
                self._paste(text)
        time.sleep(1)
        if self._chat_tail(hwnd) == before:
            self.log("  could not confirm that Claude Desktop received the message")
            self._shot("send_unconfirmed")

    def read(self):
        self.window()
        digest = self._digest()
        if digest and digest != self._hash:
            self._hash, self._changed = digest, time.time()
            self.count += 1
        if not self.count or not self.reply_file.is_file():
            return None
        text = self.reply_file.read_text(encoding="utf-8-sig", errors="replace")
        return {"text": text, "blocks": md_blocks(text), "count": self.count,
                "streaming": time.time() - self._changed < self.settle}
