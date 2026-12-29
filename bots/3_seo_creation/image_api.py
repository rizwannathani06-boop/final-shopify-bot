"""Resizes a renamed product image and uploads it to Bunny Storage; returns its CDN URL.

Settings come from file.env in the project folder (or .env next to this script), never from code or logs:
BUNNY_STORAGE_ZONE, BUNNY_STORAGE_API_KEY, BUNNY_STORAGE_REGION, BUNNY_CDN_URL, BUNNY_FOLDER, IMAGE_SIZE.
Uploads are remembered in image_urls.json, so a resumed run does not upload the same file twice.
"""
import io
import json
import os
import ssl
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

HERE = Path(__file__).parent
ENV_FILES = (HERE.parent.parent / "file.env", HERE / ".env")
CACHE_FILE = Path(os.environ.get("BOT_WORK_DIR") or HERE) / "image_urls.json"
REQUIRED = ("BUNNY_STORAGE_ZONE", "BUNNY_STORAGE_API_KEY", "BUNNY_CDN_URL")
MAX_TRIES = 5  # fatal errors (bad key / HTTP 4xx) stop after this; timeouts keep retrying


def load_env():
    for path in ENV_FILES:
        if not path.exists():
            continue
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


load_env()
_log = print
_wait_for_internet = lambda: None
_cache = json.loads(CACHE_FILE.read_text(encoding="utf-8")) if CACHE_FILE.exists() else {}


_CACHE_LOCK = threading.Lock()


def setup(log, wait_for_internet):
    global _log, _wait_for_internet
    _log, _wait_for_internet = log, wait_for_internet


def env(key):
    return os.environ.get(key, "").strip()


def enabled():
    return all(env(k) for k in REQUIRED)


def size():
    return int(env("IMAGE_SIZE") or 0)


def storage_url(name):
    region = env("BUNNY_STORAGE_REGION").lower()
    host = "storage.bunnycdn.com" if region in ("", "de", "falkenstein") else f"{region}.storage.bunnycdn.com"
    path = "/".join(p for p in (env("BUNNY_STORAGE_ZONE"), env("BUNNY_FOLDER").strip("/"), name) if p)
    return f"https://{host}/{urllib.parse.quote(path)}"


def cdn_url(name):
    path = "/".join(p for p in (env("BUNNY_FOLDER").strip("/"), name) if p)
    return f"{env('BUNNY_CDN_URL').rstrip('/')}/{urllib.parse.quote(path)}"


def prepare(path):
    """Image as WebP bytes; with IMAGE_SIZE set it is fitted into a white IMAGE_SIZE x IMAGE_SIZE square."""
    from PIL import Image
    side = size()
    with Image.open(path) as im:
        im.load()
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            flat = Image.new("RGB", im.size, "white")
            flat.paste(im, mask=im.getchannel("A"))
            im = flat
        else:
            im = im.convert("RGB")
        if side:
            scale = side / max(im.size)
            im = im.resize((max(1, round(im.width * scale)), max(1, round(im.height * scale))), Image.LANCZOS)
            canvas = Image.new("RGB", (side, side), "white")
            canvas.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
            im = canvas
        buf = io.BytesIO()
        im.save(buf, "WEBP", quality=90, method=6)
    return buf.getvalue()


def ssl_context():
    """Python on this PC cannot verify HTTPS certificates by itself, so use certifi's list when it is installed."""
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        return ssl.create_default_context()


def _send(name, data):
    req = urllib.request.Request(storage_url(name), data=data, method="PUT", headers={
        "AccessKey": env("BUNNY_STORAGE_API_KEY"), "Content-Type": "application/octet-stream"})
    try:
        with urllib.request.urlopen(req, timeout=180, context=ssl_context()) as resp:
            if resp.status not in (200, 201):
                raise RuntimeError(f"Bunny answered HTTP {resp.status}")
    except urllib.error.HTTPError as e:
        hint = " - check BUNNY_STORAGE_API_KEY and BUNNY_STORAGE_ZONE" if e.code == 401 else ""
        raise RuntimeError(f"Bunny answered HTTP {e.code}{hint}") from None
    return cdn_url(name)


def _fatal_upload(e):
    """Auth / missing-zone errors will not recover by retrying. Timeouts and SSL drops will."""
    text = str(e)
    if isinstance(e, urllib.error.HTTPError) and e.code in (401, 403):
        return True
    return "HTTP 401" in text or "HTTP 403" in text


def upload(path):
    path = Path(path)
    name = path.stem + ".webp"
    key = f"{path.resolve()}|{path.stat().st_size}|{size()}"
    if key in _cache:
        return _cache[key]
    data = prepare(path)
    attempt = 0
    while True:
        attempt += 1
        _wait_for_internet()
        try:
            url = _send(name, data)
            break
        except Exception as e:
            if _fatal_upload(e):
                _log(f"  image upload failed for {name} ({type(e).__name__}: {str(e)[:150]}) - try {attempt}/{MAX_TRIES}")
                if attempt >= MAX_TRIES:
                    raise SystemExit(f"Bunny upload failed for {name} after {MAX_TRIES} tries ({str(e)[:150]}). "
                                     f"Check the Bunny settings in file.env, then click Resume.")
            else:
                _log(f"  image upload failed for {name} ({type(e).__name__}: {str(e)[:150]}) - try {attempt}, retrying")
            time.sleep(min(60, 10 * min(attempt, 6)))
    with _CACHE_LOCK:  # several Local SEO workers upload at the same time
        _cache[key] = url
        CACHE_FILE.write_text(json.dumps(_cache, indent=1), encoding="utf-8")
    return url
