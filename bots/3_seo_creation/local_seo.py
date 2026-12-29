"""Local SEO: Claude Code (on this PC, no Claude Desktop window) writes the SEO content of every product.

For every product in the batch files:
  1. product.json (the sheet row + the image list) is written to <output>/local/<SKU>/
  2. Claude Code is started headless (claude -p). It reads the store rules, looks at every image itself,
     checks the categories in the taxonomy files and writes result.json in that folder.
  3. The result is checked with the same checks as the Desktop bot (required columns, categories,
     brand names, every image named). A problem is sent back to Claude Code to fix (up to 3 tries).
  4. bot.py's own save_result() writes it: price calculator, weights, colours, categories, image renaming,
     Bunny upload, products_output.csv, master files and product types. So the export is exactly the same.

Claude Code must be signed in once: run claude in a terminal and type /login.
"""
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bot  # noqa: E402  same config, env, CSV, images, Bunny and master files as the Desktop bot
_LOG_LOCK = threading.Lock()
_ORIGINAL_LOG = bot.log
_TLS = threading.local()


WORKER_STATE = {}  # worker number -> what the dashboard shows for it
_DONE_LIST = []  # last finished products, newest first


def emit_workers():
    """One @@WORKERS line: the dashboard draws a live card for every worker from it (call under _LOG_LOCK)."""
    rows = [dict(v, n=k) for k, v in sorted(WORKER_STATE.items())]
    print("@@WORKERS " + json.dumps({"workers": rows, "recent": _DONE_LIST[:8], "ts": time.time()}), flush=True)


def worker_update(**fields):
    n = getattr(_TLS, "worker", None)
    if n is None:
        return
    with _LOG_LOCK:
        WORKER_STATE.setdefault(n, {}).update(fields)
        emit_workers()


def worker_finished(sku, batch, result):
    n = getattr(_TLS, "worker", None)
    with _LOG_LOCK:
        _DONE_LIST.insert(0, {"sku": sku, "batch": batch, "result": result, "worker": n, "at": time.time()})
        if n is not None:
            WORKER_STATE[n] = {"state": "free", "since": time.time()}
        emit_workers()


def log(*parts):
    """bot.log, safe for several workers at once; each worker's lines start with its tag (e.g. [W2])."""
    tag = getattr(_TLS, "tag", "")
    with _LOG_LOCK:
        _ORIGINAL_LOG(*((tag,) + parts if tag else parts))
        n = getattr(_TLS, "worker", None)
        if n is not None and n in WORKER_STATE:
            now = re.sub(r"\s+", " ", " ".join(str(p) for p in parts)).strip()
            WORKER_STATE[n]["now"] = re.sub(r"^\[claude\]\s*", "", now)[:160]
            emit_workers()


bot.log = log  # bot's own functions (save_result, skip_product ...) log through the same lock and tag
import seo_audit  # noqa: E402

ROOT = HERE.parents[1]
INSTRUCTIONS = ROOT / "Claude Project Instructions.txt"
TAXONOMY_DIR = ROOT / "Claude Project Files"
LOCAL_DIR = bot.WORK / "local"
MODEL = bot.CFG.get("local_model") or "haiku"
PREVIEW_SIZE = int(bot.CFG.get("local_image_size") or 800)  # Claude sees smaller copies: far fewer tokens
CLAUDE_TIMEOUT = int(bot.CFG.get("local_timeout_minutes") or 20) * 60
MAX_TRIES = 3
LIMIT_EXIT_CODE = 3
AUTO_CONTINUE = bot.CFG.get("local_auto_continue", True) is not False  # wait for a limit reset by itself
def _locked(fn):
    def run(*a, **k):
        with SAVE_LOCK:
            return fn(*a, **k)
    return run


# the shared files: one worker at a time (the slow image upload before them runs in parallel)
bot.append_rows = _locked(bot.append_rows)
bot.record_types = _locked(bot.record_types)
WORKERS = int(bot.CFG.get("local_workers") or 3)  # Claude Code sessions at the same time, one login
bot.UPLOAD_THREADS = int(bot.CFG.get("local_upload_threads") or 4)  # images of one product uploaded together
# Upload line: a worker hands a finished product (content written and audited) to an uploader and takes the next
# product at once, instead of waiting ~2 minutes for WebP + Bunny. 0 = the old way (each worker saves its own).
UPLOADERS = int(bot.CFG.get("local_uploaders", 3) or 0)
_SAVE_QUEUE = None  # set in main() when UPLOADERS > 0
SAVE_LOCK = threading.RLock()  # one worker at a time writes the CSV, master files, Bunny and the state
# sheet columns that only help the bots, not the writing
HIDDEN_COLS = {"images folder", "image links", "description html", "images downloaded", "status"}
LOGIN_RE = re.compile(r"not logged in|please run /login|invalid api key|authentication", re.I)


# ----------------------------------------------------------------- Claude Code
def find_cli():
    """claude.exe: config.json local_claude_cli, the normal install, PATH, then the copy inside Claude Desktop."""
    candidates = [bot.CFG.get("local_claude_cli") or "",
                  str(Path.home() / ".local" / "bin" / "claude.exe"),
                  shutil.which("claude") or ""]
    bundled = Path(os.environ.get("LOCALAPPDATA", "")) / "Claude-Data"
    if bundled.is_dir():
        found = sorted(bundled.glob("*/claude-code/*/*/claude.exe"), key=lambda p: p.stat().st_mtime, reverse=True)
        candidates += [str(p) for p in found]
    for path in candidates:
        if path and Path(path).is_file():
            return path
    bot.stop_run("Claude Code was not found on this PC. Install it, or set local_claude_cli in "
                 "bots\\3_seo_creation\\config.json to the path of claude.exe.")


IMAGE_EXTS = {".webp", ".jpg", ".jpeg", ".png", ".gif"}


def short(text, size=160):
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    return text if len(text) <= size else text[:size - 3] + "..."


def describe_tool(name, args, image_names):
    """One readable log line for each thing Claude Code does."""
    path = str(args.get("file_path") or args.get("path") or "")
    base = Path(path).name if path else ""
    if name == "Read":
        if Path(base).suffix.lower() in IMAGE_EXTS:
            m = re.match(r"image-(\d+)\.jpg$", base)
            number = int(m.group(1)) if m else (image_names.index(base) + 1 if base in image_names else 0)
            name = image_names[number - 1] if 0 < number <= len(image_names) else base
            return f"looking at image {number or '?'}/{len(image_names)}: {name}"
        return {"rules.txt": "reading the store rules (rules.txt)",
                "product.json": "reading the product sheet row (product.json)",
                "result.json": "checking its result.json"}.get(base, f"reading {base or path}")
    if name == "Grep":
        where = Path(path).name if path else "files"
        return f'searching {where} for "{short(args.get("pattern"), 80)}"'
    if name == "Glob":
        return f'listing files "{short(args.get("pattern"), 80)}"'
    if name in ("Write", "Edit"):
        return f"writing {base or path}"
    return f"{name} {short(json.dumps(args, ensure_ascii=False), 100)}"


def run_claude(cli, prompt, folder, image_dir):
    """One headless Claude Code run inside the product folder. Every step is written to the log as it happens."""
    cmd = [cli, "-p", "--output-format", "stream-json", "--verbose", "--model", MODEL, "--max-turns", "80",
           "--tools", "Read,Write,Edit,Grep,Glob",  # the only tools it gets: no commands, no web, no agents
           "--allowedTools", "Read,Write,Edit,Grep,Glob", "--strict-mcp-config",
           "--add-dir", str(image_dir), "--add-dir", str(TAXONOMY_DIR)]
    env = {k: v for k, v in os.environ.items() if not k.startswith(("CLAUDECODE", "CLAUDE_CODE_"))}
    try:
        product = json.loads((folder / "product.json").read_text(encoding="utf-8"))
        image_names = [im["file_name"] for im in product.get("images", [])]
    except Exception:
        image_names = []
    started = time.time()
    proc = subprocess.Popen(cmd, cwd=str(folder), env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace",
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    timer = threading.Timer(CLAUDE_TIMEOUT, proc.kill)
    timer.start()
    final, other, step = None, [], 0
    try:
        proc.stdin.write(prompt)
        proc.stdin.close()
        for raw in proc.stdout:
            line = raw.strip()
            if not line:
                continue
            try:
                event = json.loads(line)
            except ValueError:
                other.append(line)
                log(f"    [claude] {short(line, 200)}")
                continue
            kind = event.get("type")
            if kind == "system" and event.get("subtype") == "init":
                log(f"    [claude] started (model {event.get('model', MODEL)})")
            elif kind == "assistant":
                for part in (event.get("message") or {}).get("content") or []:
                    if part.get("type") == "tool_use":
                        step += 1
                        log(f"    [claude] step {step}: {describe_tool(part.get('name'), part.get('input') or {}, image_names)}")
                    elif part.get("type") == "text" and part.get("text", "").strip():
                        log(f"    [claude] says: {short(part['text'], 200)}")
            elif kind == "user":
                for part in (event.get("message") or {}).get("content") or []:
                    if isinstance(part, dict) and part.get("type") == "tool_result" and part.get("is_error"):
                        content = part.get("content")
                        if isinstance(content, list):
                            content = " ".join(str(c.get("text", "")) for c in content if isinstance(c, dict))
                        log(f"    [claude] that step failed: {short(content, 200)}")
            elif kind == "result":
                final = event
        proc.wait()
    finally:
        timer.cancel()
    if time.time() - started >= CLAUDE_TIMEOUT:
        raise RuntimeError(f"Claude Code did not finish within {CLAUDE_TIMEOUT // 60} minutes")
    text = str((final or {}).get("result") or "")
    everything = f"{text}\n" + "\n".join(other)
    if LOGIN_RE.search(everything):
        bot.stop_run("Claude Code is not signed in. Open PowerShell, run claude, type /login and sign in, "
                     "then click Resume.")
    if bot.LIMIT_RE.search(everything):
        if AUTO_CONTINUE:
            raise LimitHit(everything)
        log(f"LIMIT: {short(everything, 300)}")
        bot.status("limit", short(everything, 300))
        raise SystemExit(LIMIT_EXIT_CODE)
    if proc.returncode != 0 or not final or final.get("is_error"):
        raise RuntimeError(f"Claude Code stopped (exit {proc.returncode}): {short(everything, 300)}")
    log(f"    [claude] finished in {round((final.get('duration_ms') or 0) / 1000)}s, "
        f"{final.get('num_turns', '?')} turns")
    return text


class LimitHit(Exception):
    pass


_GATE = {"until": 0.0}  # while the usage limit lasts, no worker starts Claude Code
_GATE_LOCK = threading.Lock()


def _limit_seconds(text):
    m = re.search(r"\|(\d{10})\b", text)  # Claude Code: "usage limit reached|<reset time as epoch>"
    secs = int(m.group(1)) - time.time() + 120 if m else bot.limit_wait_seconds(text)
    return max(secs, 10 * 60)  # never try again sooner than 10 minutes


def _limit_reached(text):
    with _GATE_LOCK:
        if time.time() < _GATE["until"]:
            return  # another worker already started the wait
        secs = _limit_seconds(text)
        _GATE["until"] = time.time() + secs
        log(f"LIMIT: {short(text, 200)}")
        log(f"  every worker waits {round(secs / 60)} min for the reset (until "
            f"{time.strftime('%H:%M', time.localtime(_GATE['until']))}), then continues by itself - "
            f"the product it was on is made again")
        bot.status("limit", "Claude usage limit reached. The bot waits for the reset and then continues by itself.",
                   _GATE["until"])


def _wait_for_gate():
    said = False
    while True:
        with _GATE_LOCK:
            left = _GATE["until"] - time.time()
            until = _GATE["until"]
        if left > 0 and not said:
            said = True
            worker_update(now=f"waiting for the usage limit reset ({time.strftime('%H:%M', time.localtime(until))})")
        with _GATE_LOCK:
            left = _GATE["until"] - time.time()
            if left <= 0:
                if _GATE["until"]:
                    _GATE["until"] = 0.0
                    log("  limit reset time reached - continuing")
                    bot.status("running")
                return
        time.sleep(min(30, max(1, left)))


def ask_claude(cli, prompt, folder, image_dir):
    """run_claude, but a usage limit pauses every worker until the reset and then runs the same step again."""
    while True:
        _wait_for_gate()
        try:
            return run_claude(cli, prompt, folder, image_dir)
        except LimitHit as e:
            _limit_reached(str(e))


# ----------------------------------------------------------------- product files
def sheet_rows(path):
    """SKU -> {column: value} for the products the Desktop bot would also make (Status OK)."""
    ws = openpyxl.load_workbook(path, read_only=True)["Products"]
    rows = list(ws.iter_rows(values_only=True))
    head = [str(h or "").strip() for h in rows[0]]
    out = {}
    for r in rows[1:]:
        item = {h: r[i] for i, h in enumerate(head) if h and i < len(r)}
        if "Status" in item and str(item["Status"] or "").strip().upper() != "OK":
            continue
        sku = re.sub(r"\(.*?\)", "", str(item.get("SKU") or "")).strip()
        if sku:
            out[sku] = item
    return out


def clean_cell(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _label_font(size):
    from PIL import ImageFont
    for name in ("arialbd.ttf", "arial.ttf", "segoeui.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def preview(src, folder, number):
    """A small JPEG copy for Claude to look at, stamped "IMAGE n" so each alt text lands on the right image.
    Only Claude sees this copy; the original file is what gets renamed and uploaded."""
    from PIL import Image, ImageDraw
    dest = folder / "preview" / f"image-{number:02d}.jpg"
    if dest.is_file() and dest.stat().st_mtime >= src.stat().st_mtime:
        return dest
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        with Image.open(src) as im:
            im = im.convert("RGB")
            im.thumbnail((PREVIEW_SIZE, PREVIEW_SIZE))
            draw = ImageDraw.Draw(im)
            font = _label_font(max(18, im.width // 16))
            text = f"IMAGE {number}"
            box = draw.textbbox((0, 0), text, font=font)
            pad = 8
            draw.rectangle((0, 0, box[2] - box[0] + 2 * pad, box[3] - box[1] + 2 * pad + 4), fill=(220, 0, 0))
            draw.text((pad - box[0], pad - box[1]), text, fill=(255, 255, 255), font=font)
            im.save(dest, "JPEG", quality=80)
        return dest
    except Exception as e:
        log(f"  could not make a small copy of {src.name} ({e}) - Claude reads the original")
        return src


def write_product(folder, sku, item, images):
    folder.mkdir(parents=True, exist_ok=True)
    for old in ("result.json",):
        (folder / old).unlink(missing_ok=True)
    data = {k: clean_cell(v) for k, v in item.items() if k.lower() not in HIDDEN_COLS and clean_cell(v)}
    data["SKU"] = sku
    product = {"sku": sku, "sheet": data,
               "images": [{"number": k, "file_name": p.name, "path": str(preview(p, folder, k))}
                          for k, p in enumerate(images, 1)]}
    (folder / "product.json").write_text(json.dumps(product, indent=1, ensure_ascii=False), encoding="utf-8")
    shutil.copy2(INSTRUCTIONS, folder / "rules.txt")


RESULT_SHAPE = """{
  "columns": {"1": "...", "2": "...", ..., "61": "..."},
  "description": "<p>...</p><p>...</p><p>...</p>",
  "bullets": "Label: sentence\\nLabel: sentence\\n...",
  "faq": "Question?\\nAnswer.\\n\\nQuestion?\\nAnswer.",
  "specifications": "Name : Value\\nName : Value\\n...",
  "images": [{"original": "exact file name", "new": "new-file-name-01.jpg", "alt": "alt text"}, ...]
}"""


def first_prompt(sku):
    return f"""You write the Shopify listing for ONE product (SKU {sku}) of the Australian store "Pretty and Practical".
Work only with the files named here. Do not ask questions; nobody will answer.

1. Read rules.txt in this folder. Follow every rule about the content: the 61 columns, description, bullet points,
   FAQ, specifications, image file names and alt text. Ignore its REPLY FORMAT, "next" and "one product per reply"
   parts: you do not reply in chat, you write a JSON file.
2. Read product.json in this folder. "sheet" holds the only facts you may use.
3. Look at EVERY image listed in product.json "images" with the Read tool, using its "path". Image 1 is the main image.
   Each picture has a red "IMAGE n" label in its top-left corner, added by us: it is the image's "number" in
   product.json. Write each alt text for the picture that carries that label, so the alt text of IMAGE 7 describes
   the picture labelled IMAGE 7. Never mention the label in any text.
4. Column 5 must be one exact line of shopify_categories.txt and column 45 one exact line of google_categories.txt
   (both in {TAXONOMY_DIR}). Search them with Grep for the product keywords; never read the whole file.
   Column 44 must be one colour name from shopify_colors.txt in the same folder.
5. SEO and AI-search (GEO) quality, on top of rules.txt. Still only facts from the sheet and the images:
   - Write every sentence in your own words. Never copy a phrase of 6 or more words from the sheet text: suppliers'
     text is on many other stores and copied text ranks lower.
   - Description, first sentence: a direct answer an AI assistant could quote alone. Say what it is, who it is for
     and 2 or 3 hard facts with numbers (size, weight, capacity, material), for example "A padded golf travel bag
     with wheels that fits most golf bags, measures 128 cm tall and weighs 2.3 kg."
   - Use the main keyword in the title, the first sentence, one bullet and one FAQ question. Work in 2 or 3 other
     phrases shoppers search for the same thing (for a golf travel bag: golf flight bag, golf travel case) once each,
     naturally. Never stuff keywords.
   - Add one practical use-case or comparison sentence that follows from the facts (for example soft-sided vs hard
     case: lighter and folds flat), never a claim the sheet does not support.
   - Column 2 URL handle: 3 to 6 words, main keyword first, for example golf-travel-bag-with-wheels-black.
   - Image file names ("new"): a short product name (2 to 4 words, with the colour) plus 1 to 3 words for what THAT
     image shows, then the 2-digit number. Every image gets its own name. Image 1 (the main image) may have the
     product name only. For example: corner-computer-desk-black-01.jpg, corner-computer-desk-black-drawer-02.jpg,
     corner-computer-desk-black-dimensions-03.jpg, corner-computer-desk-black-home-office-04.jpg. Never a brand
     name, never words like image or photo.
   - FAQ: 5 or 6 questions real buyers ask, each answer starting with a direct Yes/No or the fact. Include, when the
     sheet has it: the size, the weight, what is in the package, and what it fits or who it suits. Put the exact
     number in the answer.
   - Specifications: every number from the sheet or the images (for example a folded size shown in a picture).
   - Leave out boilerplate that does not fit the product (for example "assembly required" for a bag) unless the
     sheet clearly says it for this product.
6. Your result is audited by a program before it is saved. You cannot run commands or scripts: count the
   characters and words yourself while writing, then check these:
   title 60-65 characters; SEO title 50-60; SEO description 140-155; tags 8-12; description 150-250 words in 3 <p>;
   5-6 bullets; 4-6 FAQ questions ending in "?"; specifications line 4 "Brand : Pretty and Practical"; every alt
   text 8-15 words; new image names lowercase-words-NN.jpg, each describing its own image; columns 5 and 45 copied exactly from the taxonomy line.
7. Write result.json in this folder with exactly this shape (valid JSON, every value a string):
{RESULT_SHAPE}
   - "columns" has every key "1" to "61"; an empty column is "". Column 3 is "Description". Column 10 is {sku}.
     Column 31 (Inventory quantity) is always "": stock is set by a separate inventory file.
   - "images" has one entry for every image in product.json, in the same order, "original" = its file_name.
8. When result.json is written, reply with only: done"""


FIRST_SENTENCE_POINTS = ("the first sentence",)


def sheet_facts(item, size=8):
    """Short sheet lines with numbers (sizes, weights, capacity) the first sentence can use."""
    text = "\n".join(str((item or {}).get(k) or "") for k in ("Description Specification", "Description Features", "Title"))
    lines = [re.sub(r"\s+", " ", l).strip(" -*") for l in text.splitlines()]
    keep = [l for l in lines if re.search(r"\d", l) and re.search(r"(?i)cm|mm|kg|\bg\b|litre|\bl\b|capacity|weight|"
                                                                     r"dimension|size|height|width|length|load|seat|"
                                                                     r"pieces|pcs", l)]
    return list(dict.fromkeys(keep))[:size]


def fix_prompt(problems, item=None):
    lines = "\n".join(f"- {p}" for p in problems)
    extra = ""
    if any(p.startswith(FIRST_SENTENCE_POINTS) for p in problems):
        facts = "\n".join(f"  {f}" for f in sheet_facts(item)) or "  (see product.json sheet)"
        extra = f"""
For the first sentence: rewrite ONLY the first sentence of the description (keep the rest). It must start with the
main keyword (the first words of the title), say what it is and who it is for, and include 2 or 3 of these exact
numbers with their units, copied from the sheet:
{facts}
Shape: "A <main keyword> for <who/where> that measures <size> and holds/weighs <number>." Keep the description
150-250 words in 3 <p>.
"""
    return f"""result.json in this folder has these problems:
{lines}
{extra}
Read rules.txt, product.json and result.json, fix only these problems (use Grep on the taxonomy files in
{TAXONOMY_DIR} for categories, look at the images again if needed) and write result.json again in the same shape.
Then reply with only: done"""


# ----------------------------------------------------------------- result -> the Desktop bot's format
def load_result(folder):
    path = folder / "result.json"
    if not path.is_file():
        raise ValueError("result.json was not written")
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except ValueError as e:
        raise ValueError(f"result.json is not valid JSON ({e})")
    for key in ("columns", "description", "bullets", "faq", "specifications", "images"):
        if key not in data:
            raise ValueError(f'result.json has no "{key}"')
    # col 39 must be exactly the alt text of image 1: copy it, so a small wording change never skips a product
    images, cols = data.get("images"), data.get("columns")
    alt = str(images[0].get("alt", "") or "").strip() if isinstance(images, list) and images and isinstance(images[0], dict) else ""
    if alt and isinstance(cols, dict):
        cols["39"] = alt
    elif alt and isinstance(cols, list) and len(cols) >= 39:
        cols[38] = alt
    return data


def as_reply(data, header, sku):
    """The same blocks bot.parse_result reads from a Claude Desktop answer."""
    cols = data["columns"]
    if isinstance(cols, list):
        cols = {str(k): v for k, v in enumerate(cols, 1)}
    table = [["#", "Column", "Value"]]
    for n in range(1, 62):
        value = str(cols.get(str(n), "") or "").replace("|", "-").replace("\n", " ").strip()
        if n == bot.C_SKU:
            value = sku
        if n == bot.C_DESC:
            value = "Description"
        if n == 31:  # Inventory quantity stays empty: stock is set by the separate Inventory step (Stock Update File)
            value = ""
        table.append([str(n), header[n - 1], value])
    images = [["#", "Original file name", "New file name", "Alt text"]]
    for im in data["images"]:
        orig = str(im.get("original") or "").strip()
        num = re.search(r"-(\d+)\.\w+$", orig)
        images.append([num.group(1) if num else "x", orig, str(im.get("new") or "").strip(),
                       str(im.get("alt") or "").strip()])
    blocks = [{"t": "table", "rows": table}]
    for label, key in (("Description", "description"), ("Bullet points", "bullets"), ("FAQ", "faq"),
                       ("Specifications", "specifications")):
        blocks += [{"t": "text", "text": label}, {"t": "pre", "text": str(data[key] or "")}]
    blocks.append({"t": "table", "rows": images})
    return {"blocks": blocks, "text": "", "count": 0, "streaming": False}


CRITICAL_RE = re.compile(r"Product category|Google product category|brand name|image list|col 10 SKU|alt text of image 1|"
                         r"result\.json|61-column|code block|image table", re.I)


def write_report(sku, title, result, tries, points):
    """One line per product in audit_report.csv (open it in Excel to see what passed and what needs a look)."""
    path = bot.WORK / "audit_report.csv"
    with SAVE_LOCK:
        _write_report_row(path, sku, title, result, tries, points)


def _write_report_row(path, sku, title, result, tries, points):
    new = not path.exists()
    try:
        with open(path, "a", newline="", encoding="utf-8-sig" if new else "utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["Date", "SKU", "Title", "Audit result", "Tries", "Open points"])
            w.writerow([time.strftime("%Y-%m-%d %H:%M"), sku, title, result, tries, " | ".join(points)])
    except PermissionError:
        log(f"  {path.name} is open in Excel - this audit line is only in the log")


def log_audit(attempt, hard, soft):
    log(f"  AUDIT try {attempt}/{MAX_TRIES}: {len(hard)} rule problem(s), {len(soft)} SEO/GEO point(s)")
    for p in hard:
        log(f"    x {p}")
    for p in soft:
        log(f"    ~ {p}")


# ----------------------------------------------------------------- one product
def make_product(cli, sku, item, folder_from_sheet, header, products, state):
    try:
        images = bot.find_images(sku, folder_from_sheet)
    except bot.ImagesNotFound as e:
        with SAVE_LOCK:
            bot.skip_product(sku, state, f"no images: {e}")
        write_report(sku, "", "SKIPPED - no images", 0, [str(e)])
        return "skipped: no images"
    folder = LOCAL_DIR / re.sub(r'[<>:"/\\|?*\s]+', "_", sku)
    write_product(folder, sku, item, images)
    sheet = {k: clean_cell(v) for k, v in item.items() if k.lower() not in HIDDEN_COLS and clean_cell(v)}
    names = [p.name for p in images]
    log(f"{sku}: Claude Code is writing the content ({len(images)} images, model {MODEL})")
    prompt = first_prompt(sku)
    best = None  # (score, attempt, reply, hard, soft, title)
    limit, attempt = MAX_TRIES, 0
    while attempt < limit:
        attempt += 1
        worker_update(attempt=attempt, tries=limit)
        bot.wait_for_internet()
        reply, soft = None, []
        try:
            ask_claude(cli, prompt, folder, images[0].parent)
            data = load_result(folder)
            reply = as_reply(data, header, sku)
            parse = bot.parse_problem(reply, header)
            if parse:
                hard = [parse]
            else:
                hard, soft = seo_audit.audit(data, sheet, names, sku)
                broad = bot.broad_category(reply, header) if attempt == 1 else None
                if broad:
                    soft.append(f'col 5 "{broad[0]}" still has sub-categories ({", ".join(broad[1][:15])}): use the '
                                f"deepest one that really fits, or keep it if none fits")
        except (ValueError, RuntimeError) as e:
            data, hard = None, [str(e)]
        numbers = [p for p in soft if p.startswith("these numbers are not in the sheet")]
        only_numbers = numbers and not hard and len(soft) == len(numbers)
        if numbers and (attempt > 1 or only_numbers):  # a fix round only for this is not worth it; asked once is enough
            soft = [p for p in soft if p not in numbers]
            notes = [f"note (from images, not in the sheet): {p.split(':', 1)[1].split('.')[0].strip()}" for p in numbers]
        else:
            notes = []
        critical = [p for p in hard if CRITICAL_RE.search(p)] if reply else hard
        if reply is not None and not (data is None):
            title = str((data.get("columns") or {}).get("1", "")) if isinstance(data.get("columns"), dict) else ""
            score = (len(critical), len(hard), len(soft))
            if best is None or score < best[0]:
                best = (score, attempt, reply, hard, soft, title, notes)
        if not hard and not soft and reply is not None:
            log(f"  AUDIT PASSED on try {attempt}: exact taxonomy categories, every column rule, sheet facts, "
                f"images and alt texts, own wording, SEO and GEO points")
            break
        log_audit(attempt, hard, soft)
        if (attempt == limit == MAX_TRIES and reply is not None and not hard and soft
                and all(p.startswith(FIRST_SENTENCE_POINTS) for p in soft)):
            limit += 1  # only the opening sentence is left: one more short, focused try is worth it
            log("  only the first sentence is left: one extra focused try with the sheet facts")
        if attempt < limit:
            log("  sending these points back to Claude Code to fix")
            prompt = fix_prompt(hard + soft, item) if data is not None else first_prompt(sku)
    if best is None or best[0][0]:
        why = "; ".join((best[3] if best else hard))[:300]
        with SAVE_LOCK:
            bot.skip_product(sku, state, f"audit failed after {MAX_TRIES} tries: {why}")
        write_report(sku, best[5] if best else "", "SKIPPED - audit failed", MAX_TRIES, (best[3] + best[4]) if best else hard)
        return "skipped: audit failed"
    _, tries, reply, hard, soft, title, notes = best
    if not hard and not soft:
        result = "PASS" if tries == 1 else f"PASS after {tries} tries"
    else:
        result = "SAVED - check the open points"
        log(f"  saving the best version (try {tries}); open points are in audit_report.csv")
    for n in notes:
        log(f"  {n}")
    write_report(sku, title, result, tries, hard + soft + notes)
    (folder / "reply.json").write_text(json.dumps(reply, indent=1, ensure_ascii=False), encoding="utf-8")
    # images are copied, made WebP and uploaded to Bunny (each product has its own images); only the CSV / master /
    # types writes inside save_result are one at a time (see _locked)
    if _SAVE_QUEUE is not None:
        worker_update(state="waiting", now="waiting for a free place in the upload line")
        _SAVE_QUEUE.put((reply, header, products, state, sku, result))  # waits only while the line is full
        log(f"  {sku}: content ready ({result}) - handed to the upload line, taking the next product")
        return result + " (upload line)"
    bot.save_result(reply, header, products, state, asked_sku=sku)
    return result


# ----------------------------------------------------------------- sheet order
def sort_output():
    """Workers finish in any order: put products_output.csv back in the order of the batch sheets.
    A product = its main row (with a Title) and the image rows under it; they always move together."""
    path = bot.OUTPUT_CSV
    if not path.exists() or not bot.ALL_ORDER:
        return
    rows = None
    for attempt in range(60):
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                rows = list(csv.reader(f))
            break
        except PermissionError:
            time.sleep(0.5)
    if rows is None:
        log(f"{path.name} is open in Excel - not put in sheet order this time (close it; the next run does it)")
        return
    if len(rows) < 3:
        return
    header, groups = rows[0], []
    for r in rows[1:]:
        if not any(r):
            continue
        if r[0].strip() or not groups:  # a Title starts a new product
            groups.append([r])
        else:
            groups[-1].append(r)
    place = {sku: i for i, sku in enumerate(bot.ALL_ORDER)}
    col = bot.C_SKU - 1
    sku_of = lambda g: g[0][col] if len(g[0]) > col else ""
    # only the products of these batches change places, inside the slots they already have;
    # older products in the file (earlier sections or jobs) stay exactly where they are
    slots = [i for i, g in enumerate(groups) if sku_of(g) in place]
    mine = sorted((groups[i] for i in slots), key=lambda g: place[sku_of(g)])
    ordered = list(groups)
    for i, g in zip(slots, mine):
        ordered[i] = g
    if ordered == groups:
        return
    tmp = path.with_name(path.stem + "_sorting.tmp")
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        for g in ordered:
            w.writerows(g)
    # a reader (dashboard, a check) holding the file for a moment also blocks the swap: try for ~30 s
    for attempt in range(60):
        try:
            os.replace(tmp, path)
            break
        except PermissionError:
            time.sleep(0.5)
    else:
        tmp.unlink(missing_ok=True)
        log(f"{path.name} is open in Excel - not put in sheet order this time (close it; the next run does it)")
        return
    log(f"{path.name} put in sheet order ({len(ordered)} products, {sum(len(g) for g in ordered)} rows; "
        f"rows of each product kept together)")


# ----------------------------------------------------------------- run
def main():
    cli = find_cli()
    log(f"Local SEO with Claude Code: {cli} (model {MODEL})")
    if not INSTRUCTIONS.is_file():
        bot.stop_run(f"{INSTRUCTIONS.name} is missing in {ROOT}.")
    header = bot.read_header()
    bot.load_calculator()
    bot.sync_types_from_output()
    for path in (bot.OUTPUT_CSV, bot.PENDING_CSV):
        if path.exists():
            bot.master_store.sync_csv(path, os.environ.get("BOT_JOB", ""), os.environ.get("BOT_SCRAPE_FILE", ""), log)
    bot.image_api.setup(log, bot.wait_for_internet)
    log("Bunny image upload: " + ("on" if bot.image_api.enabled() else "off (Bunny settings missing in file.env)"))
    natural = lambda p: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.name)]
    batches = sorted(Path(bot.CFG["batch_folder"]).glob("batch*.xlsx"), key=natural)
    if not batches:
        raise SystemExit(f"No batch*.xlsx files found in {bot.CFG['batch_folder']}")
    log("batches:", ", ".join(b.name for b in batches))
    work = []
    for b in batches:
        products = bot.batch_products(b)  # also fills the sheet prices and weights save_result uses
        rows = sheet_rows(b)
        for sku in products:
            if sku not in bot.ALL_SKUS:
                bot.ALL_SKUS.add(sku)
                bot.ALL_ORDER.append(sku)
                work.append((b, sku, rows.get(sku, {}), products))
    state = bot.load_state()
    todo = [w for w in work if w[1] not in set(state["done"])]
    log(f"{len(work)} products in {len(batches)} batches, {len(todo)} left to make.")
    test_limit = int(os.environ.get("BOT_LOCAL_MAX") or bot.CFG.get("local_max_products") or 0)
    if 0 < test_limit < len(todo):
        todo = todo[:test_limit]
        log(f"TEST RUN: only the next {test_limit} products this time (local_max_products in config.json; 0 = all)")
    bot.progress(state)
    workers = max(1, min(WORKERS, len(todo) or 1))
    log(f"{workers} Claude Code worker(s) at the same time (config local_workers)")
    queue, busy, stop = list(todo), {}, threading.Event()
    failure = []  # the first SystemExit of a worker (not signed in, usage limit ...) stops the whole run

    def worker(n):
        while not stop.is_set():
            with SAVE_LOCK:
                if not queue:
                    return
                b, sku, item, products = queue.pop(0)  # under the lock: no two workers can take the same product
                busy[n] = sku
                taken = len(todo) - len(queue)
                bot.progress(state, ", ".join(busy.values()))
                bot.flush_pending(header)
            _TLS.tag = f"[W{n}]" if workers > 1 else ""
            _TLS.worker = n
            with _LOG_LOCK:
                WORKER_STATE[n] = {"state": "working", "sku": sku, "batch": b.stem, "number": taken,
                                   "of": len(todo), "since": time.time(), "attempt": 1, "tries": MAX_TRIES}
            log(f"took product {taken} of {len(todo)}: {sku} ({b.name})")
            result = "error"
            try:
                result = make_product(cli, sku, item, products.get(sku), header, products, state) or "done"
            except SystemExit as e:
                failure.append(e)
                stop.set()
                result = "stopped"
                return
            except Exception as e:  # one broken product must not stop the other workers
                log(f"  ERROR on {sku}: {type(e).__name__}: {e} - Resume tries it again")
            finally:
                worker_finished(sku, b.stem, result)
                with SAVE_LOCK:
                    busy.pop(n, None)
                    bot.progress(state, ", ".join(busy.values()))

    def run_worker(n):
        try:
            worker(n)
        finally:
            with _LOG_LOCK:
                WORKER_STATE[n] = {"state": "stopped" if stop.is_set() else "finished", "since": time.time()}
                emit_workers()

    global _SAVE_QUEUE
    uploaders = []
    if UPLOADERS > 0 and todo:
        import queue as _queue
        _SAVE_QUEUE = _queue.Queue(maxsize=UPLOADERS * 2)  # a short line: a Stop loses few finished products
        log(f"upload line: {UPLOADERS} uploader(s), {bot.UPLOAD_THREADS} images at a time each "
            f"(config local_uploaders); workers do not wait for Bunny")

        def uploader(k):
            _TLS.tag, _TLS.worker = f"[U{k}]", None
            while True:
                job = _SAVE_QUEUE.get()
                try:
                    if job is None:
                        return
                    reply, hdr, products, st, sku, result = job
                    t0 = time.time()
                    log(f"saving {sku}: WebP + Bunny upload + CSV ({_SAVE_QUEUE.qsize()} more waiting)")
                    try:
                        bot.save_result(reply, hdr, products, st, asked_sku=sku)
                        log(f"{sku}: saved in {time.time() - t0:.0f}s")
                    except SystemExit as e:
                        failure.append(e)
                        stop.set()
                    except Exception as e:  # this product is not marked done: Resume makes it again
                        log(f"  ERROR saving {sku}: {type(e).__name__}: {e} - Resume makes it again")
                finally:
                    _SAVE_QUEUE.task_done()

        uploaders = [threading.Thread(target=uploader, args=(k,), daemon=True) for k in range(1, UPLOADERS + 1)]
        for t in uploaders:
            t.start()
    with _LOG_LOCK:
        for n in range(1, workers + 1):
            WORKER_STATE[n] = {"state": "starting", "since": time.time()}
        emit_workers()
    threads = [threading.Thread(target=run_worker, args=(n,), daemon=True) for n in range(1, workers + 1)]
    for i, t in enumerate(threads):
        t.start()
        if i < len(threads) - 1:
            time.sleep(3)  # start them a little apart
    for t in threads:
        t.join()
    if uploaders:
        if _SAVE_QUEUE.qsize():
            log(f"all products written; the upload line is finishing {_SAVE_QUEUE.qsize()} more")
        for _ in uploaders:
            _SAVE_QUEUE.put(None)
        for t in uploaders:
            t.join()
        _SAVE_QUEUE = None
    bot.flush_pending(header)
    sort_output()
    if failure:
        if workers > 1:
            log("stopping: the other workers finished their current product first")
        raise failure[0]
    bot.flush_pending(header)
    bot.record_types([], quiet=True)
    sort_output()
    if 0 < test_limit and len(todo) == test_limit:
        left = [s for s in bot.ALL_ORDER if s not in set(bot.load_state()["done"])]
        if left:
            bot.stop_run(f"Test run finished: {test_limit} products made, {len(left)} left. Check audit_report.csv, "
                         f"then set local_max_products to 0 in config.json and click Resume for the rest.")
    saved = bot.load_state()["done"]
    missing = [s for s in bot.ALL_ORDER if s not in saved]
    if missing:
        raise SystemExit(f"Final check failed: {len(missing)} products are not in {bot.OUTPUT_CSV.name} "
                         f"({', '.join(missing)}). Click Resume to make them.")
    print("@@PROGRESS " + json.dumps({"done": len(bot.ALL_SKUS), "total": len(bot.ALL_SKUS), "item": ""}), flush=True)
    log(f"Final check: all {len(bot.ALL_SKUS)} products of {len(batches)} batches are in {bot.OUTPUT_CSV.name}.")


if __name__ == "__main__":
    log("=== local SEO (Claude Code) started ===")
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0, bot.STOP_EXIT_CODE, LIMIT_EXIT_CODE):
            log(f"STOPPED: {e.code}")
        raise
    except BaseException:
        import traceback
        log("CRASH:\n" + traceback.format_exc())
        raise
