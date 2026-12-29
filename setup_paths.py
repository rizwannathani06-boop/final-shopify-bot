"""Make this folder ready to run on this PC. Setup.bat starts it.

It installs what the bots need, creates the folders and file.env, points every saved path at this
folder, then opens each account that needs a sign-in. It is safe to run again: whatever is already
there is kept. Passwords are typed only into the real sign-in pages, never here.

Setup.bat --check   only shows what is ready and what is missing, and changes nothing
"""
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SKIP_DIRS = {"browser_profiles", "chrome-profile", "__pycache__", ".git", "node_modules"}
ANCHORS = (
    "\\jobs\\",
    "\\bots\\",
    "\\dashboard\\",
    "\\master\\",
    "\\collections\\",
    "\\collections reviews\\",
    "\\reviews allocation\\",
)
PATH_RE = re.compile(r"[A-Za-z]:\\(?:[^\\\"\r\n<>|*?\x00]+\\)*[^\\\"\r\n<>|*?\x00]*")
JSON_STRING_RE = re.compile(r'"(?:[^"\\]|\\.)*"')


def relocate(text):
    def one(match):
        raw = match.group(0).rstrip("\\")
        folded = raw.lower()
        root_text = str(ROOT).lower()
        if folded.startswith(root_text + "\\") or folded == root_text:
            return match.group(0)
        for anchor in ANCHORS:
            at = folded.find(anchor.lower())
            if at == -1:
                continue
            relative = raw[at + 1:]
            return str(ROOT / relative)
        return match.group(0)

    return PATH_RE.sub(one, text)


def relocate_json(text):
    """JSON writes each backslash twice, so every string is decoded, moved and written back on its own."""
    def one(match):
        value = json.loads(match.group(0))
        updated = relocate(value)
        return match.group(0) if updated == value else json.dumps(updated, ensure_ascii=False)

    json.loads(text)  # a broken file is left alone
    return JSON_STRING_RE.sub(one, text)


def rewrite_text_file(path):
    try:
        original = path.read_text(encoding="utf-8")
        updated = relocate_json(original) if path.suffix.lower() == ".json" else relocate(original)
    except (OSError, ValueError):  # unreadable, not UTF-8 or not valid JSON
        return 0
    if updated == original:
        return 0
    path.write_text(updated, encoding="utf-8")
    return 1


def rewrite_workbook(path):
    import openpyxl
    try:
        book = openpyxl.load_workbook(path)
    except Exception as error:
        print(f"  Could not open {path.name}: {error}")
        return 0
    changed = 0
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and ":\\" in cell.value:
                    updated = relocate(cell.value)
                    if updated != cell.value:
                        cell.value = updated
                        changed += 1
    if changed:
        try:
            book.save(path)
        except PermissionError:
            print(f"  {path} is open in Excel. Close it and run Setup again.")
            return 0
    book.close()
    return 1 if changed else 0


def rewrite_saved_paths():
    changed = 0
    for folder, dirs, files in os.walk(ROOT):
        dirs[:] = [name for name in dirs if name not in SKIP_DIRS and not name.startswith(".")]
        for name in files:
            path = Path(folder) / name
            if name.startswith("~$"):
                continue
            suffix = path.suffix.lower()
            if suffix == ".xlsx":
                changed += rewrite_workbook(path)
            elif suffix in {".json", ".csv", ".txt"}:
                changed += rewrite_text_file(path)
    return changed


def bring_profiles_inside():
    local = os.environ.get("LOCALAPPDATA", "")
    pairs = [
        (Path(r"C:\AU SHOPIFY\ebay_bot\browser_profile"), ROOT / "browser_profiles" / "ebay"),
        (Path(local) / "Temp" / "amz-check-profile", ROOT / "browser_profiles" / "amazon"),
        (Path(r"C:\AU SHOPIFY\chrome_bot_profile"), ROOT / "browser_profiles" / "claude"),
    ]
    for source, dest in pairs:
        dest.mkdir(parents=True, exist_ok=True)
        if source.is_dir() and not any(dest.iterdir()):
            print(f"  Copying the Chrome login from {source}")
            shutil.copytree(source, dest, dirs_exist_ok=True)


def install_packages():
    print("Installing Python packages...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", str(ROOT / "requirements.txt")])


FOLDERS = ("jobs", "master", "collections", "collections reviews", "reviews allocation", "inventory update", "_tmp")
ENV_FILE = ROOT / "file.env"
ENV_EXAMPLE = ROOT / "bots" / "3_seo_creation" / ".env.example"
CHATGPT_PROFILE = ROOT / "bots" / "5_image_change" / "bot_data" / "chrome-profile"  # images + review writing
SHOPIFY_PROFILE = ROOT / "browser_profiles" / "shopify"
CLAUDE_FAMILY = "Claude_pzs8sxrjxfjjc"  # the Claude Desktop package that desktop_chat.py opens
CLAUDE_APP = f"shell:AppsFolder\\{CLAUDE_FAMILY}!Claude"
CLAUDE_DOWNLOAD = "https://claude.ai/download"
PACKAGE_MODULES = ("fastapi", "uvicorn", "multipart", "openpyxl", "playwright", "PIL", "certifi")


def ask(text):
    try:
        return input(text).strip().lower()
    except EOFError:
        return "s"


def read_json(relative):
    return json.loads((ROOT / relative).read_text(encoding="utf-8"))


# ------------------------------------------------------------------ what is on this PC
def find_chrome():
    for base in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        path = Path(os.environ.get(base) or "") / "Google" / "Chrome" / "Application" / "chrome.exe"
        if os.environ.get(base) and path.is_file():
            return path
    return None


def has_claude_desktop():
    command = f"(Get-AppxPackage | Where-Object PackageFamilyName -eq '{CLAUDE_FAMILY}').Name"
    out = subprocess.run(["powershell", "-NoProfile", "-Command", command], capture_output=True, text=True)
    return bool(out.stdout.strip())


def find_claude_code():
    """The places local_seo.py looks in, plus a winget install that this window's PATH does not have yet."""
    local = Path(os.environ.get("LOCALAPPDATA", ""))
    found = [Path.home() / ".local" / "bin" / "claude.exe", Path(shutil.which("claude") or "-")]
    found += (local / "Claude-Data").glob("*/claude-code/*/*/claude.exe")
    found.append(local / "Microsoft" / "WinGet" / "Links" / "claude.exe")
    found += (local / "Microsoft" / "WinGet" / "Packages").glob("Anthropic.ClaudeCode*/claude.exe")
    return next((path for path in found if path.is_file()), None)


def claude_code_signed_in(cli):
    try:
        out = subprocess.run([str(cli), "auth", "status", "--json"], capture_output=True, text=True, timeout=60)
        return bool(json.loads(out.stdout).get("loggedIn"))
    except (OSError, ValueError, AttributeError, subprocess.TimeoutExpired):
        return False


def env_values():
    values = {}
    if ENV_FILE.is_file():
        for line in ENV_FILE.read_text(encoding="utf-8-sig").splitlines():
            if "=" in line and not line.strip().startswith("#"):
                key, value = line.split("=", 1)
                values[key.strip()] = value.strip()
    return values


def bunny_ready():
    values = env_values()
    return all(values.get(key) for key in ("BUNNY_STORAGE_ZONE", "BUNNY_STORAGE_API_KEY", "BUNNY_CDN_URL"))


# ------------------------------------------------------------------ steps
def winget_install(name, package):
    if not shutil.which("winget"):
        return
    print(f"  Installing {name}...")
    subprocess.run(["winget", "install", "-e", "--id", package, "--source", "winget",
                    "--accept-package-agreements", "--accept-source-agreements"])


def install_programs():
    if find_chrome():
        print("  Google Chrome: already installed")
    else:
        winget_install("Google Chrome", "Google.Chrome")
        if not find_chrome():
            print("  Chrome was not installed. Install it from the page that opens.")
            os.startfile("https://www.google.com/chrome/")
            ask("  Press Enter when Chrome is installed: ")
    if has_claude_desktop():
        print("  Claude Desktop: already installed")
    else:
        # The bots open the package from Claude's own download page, so that page is used, not winget.
        print("  Claude Desktop: download and install it from the page that opens.")
        os.startfile(CLAUDE_DOWNLOAD)
        ask("  Press Enter when Claude Desktop is installed: ")
    if find_claude_code():
        print("  Claude Code: already installed")
    else:
        winget_install("Claude Code", "Anthropic.ClaudeCode")


def make_env_file():
    if not ENV_FILE.is_file():
        shutil.copyfile(ENV_EXAMPLE, ENV_FILE)
    if bunny_ready():
        print("  file.env: Bunny settings are filled in")
        return
    print("  file.env needs the Bunny Storage settings (zone, API key, region, CDN link, folder).")
    print("  Without them the image links stay blank. Copying file.env from the old PC also works.")
    if ask("  Press Enter to open file.env in Notepad, or type S to skip: ") != "s":
        subprocess.run(["notepad.exe", str(ENV_FILE)])


def open_chrome(profile, *urls):
    profile.mkdir(parents=True, exist_ok=True)
    subprocess.Popen([str(find_chrome()), f"--user-data-dir={profile}", "--no-first-run",
                      "--no-default-browser-check", *urls])


def project_urls():
    """The ChatGPT projects the image bot and the review bot open."""
    urls = []
    for script in ("bots/5_image_change/chatgpt_image_bot.py", "bots/review_writing/bot.py"):
        found = re.search(r'^PROJECT_URL = "([^"]+)"', (ROOT / script).read_text(encoding="utf-8"), re.M)
        if found:
            urls.append(found.group(1))
    return urls


def sign_in(number, name, notes, open_it):
    print(f"\n  {number}. {name}")
    for note in notes:
        print(f"     {note}")
    if ask("     Press Enter to open it, or type S to skip: ") == "s":
        print("     Skipped. Run Setup again to do it later.")
        return
    try:
        open_it()
    except OSError as error:
        print(f"     Could not open it: {error}")
        return
    ask("     Press Enter here when you are signed in: ")


def sign_ins():
    seo = read_json("bots/3_seo_creation/config.json")
    collections = read_json("bots/collections_create/config.json")
    if has_claude_desktop():
        sign_in(1, "Claude Desktop (SEO, collections, collection mapping)", [
            "Sign in with the account that has these projects:",
            f'"{seo["desktop_project"]}", "{collections["claude_project"]}", "Shopify collection mapping"',
            "With another account, create projects with exactly these names. The instructions for the first",
            'are in "Claude Project Instructions.txt" and its files are in "Claude Project Files".',
            "When Claude asks to use the job folder during a run, allow it.",
        ], lambda: subprocess.Popen(["explorer.exe", CLAUDE_APP]))
    else:
        print("\n  1. Claude Desktop is not installed, so its sign-in is skipped.")

    cli = find_claude_code()
    if not cli:
        print("\n  2. Claude Code is not installed, so its sign-in is skipped.")
    elif claude_code_signed_in(cli):
        print("\n  2. Claude Code (Local SEO): already signed in")
    else:
        sign_in(2, "Claude Code (Local SEO)", ["A browser page opens. Sign in with your Claude account."],
                lambda: subprocess.run([str(cli), "auth", "login"]))

    if not find_chrome():
        print("\n  Chrome is not installed, so the ChatGPT and Shopify sign-ins are skipped.")
        return
    sign_in(3, "ChatGPT (Image Generation, Review writing)", [
        "Two project tabs open. Sign in with the ChatGPT account that owns them.",
        "Another account cannot open them: put its own project links in PROJECT_URL in",
        "bots\\5_image_change\\chatgpt_image_bot.py and bots\\review_writing\\bot.py.",
        "Close that Chrome window when you are done.",
    ], lambda: open_chrome(CHATGPT_PROFILE, *project_urls()))
    sign_in(4, "Shopify admin (Collection Making and Uploading)", [
        f'Store: {collections["collections_url"]}',
        "Close that Chrome window when you are done.",
    ], lambda: open_chrome(SHOPIFY_PROFILE, collections["collections_url"]))
    print("\n  eBay and Amazon need no sign-in. Their Chrome profiles are made on the first run.")


def report():
    """What is ready. Returns False when something every bot needs is missing."""
    packages = [name for name in PACKAGE_MODULES if importlib.util.find_spec(name) is None]
    cli = find_claude_code()
    needed = [
        ("Python packages", not packages, "run Setup.bat"),
        ("Google Chrome", bool(find_chrome()), "https://www.google.com/chrome/"),
    ]
    per_bot = [
        ("Claude Desktop", has_claude_desktop(), f"SEO, collections: {CLAUDE_DOWNLOAD}"),
        ("Claude Code", bool(cli), "Local SEO"),
        ("Claude Code sign-in", bool(cli) and claude_code_signed_in(cli), "Local SEO: run Setup.bat"),
        ("Bunny settings in file.env", bunny_ready(), "image links stay blank without them"),
        ("ChatGPT Chrome profile", (CHATGPT_PROFILE / "Local State").is_file(), "images, review writing"),
        ("Shopify Chrome profile", (SHOPIFY_PROFILE / "Local State").is_file(), "collections"),
        ("collections\\collections_menu.xlsx", (ROOT / "collections" / "collections_menu.xlsx").is_file(),
         "collections: copy it from the old PC"),
        ("master\\products_master.csv", (ROOT / "master" / "products_master.csv").is_file(),
         "copy the master folder from the old PC, or a new one starts empty"),
    ]
    print("\nWhat is ready on this PC:")
    for name, ready, hint in needed + per_bot:
        print(f"  [{'OK' if ready else '--'}] {name}" + ("" if ready else f"   ({hint})"))
    print("  A Chrome profile marked OK exists. Setup cannot see whether it is still signed in.")
    return all(ready for _, ready, _ in needed)


def main():
    print(f"Final Bot folder: {ROOT}")
    if "--check" in sys.argv:
        report()
        return 0
    print("\nSetup installs the Python packages, and Google Chrome and Claude Code if they are missing,")
    print("then opens the accounts the bots use so you can sign in.")
    if ask("Press Enter to start, or type S to stop: ") == "s":
        return 1
    print("\n[1/5] Python packages")
    install_packages()
    print("\n[2/5] Programs")
    install_programs()
    print("\n[3/5] Folders and settings")
    for name in FOLDERS:
        (ROOT / name).mkdir(exist_ok=True)
    bring_profiles_inside()
    make_env_file()
    print("\n[4/5] Moving saved paths onto this folder (slow when there are many jobs)...")
    print(f"  Updated {rewrite_saved_paths()} file(s).")
    print("\n[5/5] Sign-ins")
    sign_ins()
    if not report():
        print("\nSetup is not complete. Fix the lines marked -- at the top, then run Setup again.")
        return 1
    print("\nSetup is complete.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except subprocess.CalledProcessError as error:
        print(f"Package install failed (exit {error.returncode}). Install Python, then run Setup again.")
        sys.exit(1)
