"""One-way backup of the shared data folders into Google Drive.

The dashboard runs this in the background. Files go from this PC to My Drive, never back:

- My Drive/Final Bot Backup (<PC name>)/latest        the newest copy of every file
- My Drive/Final Bot Backup (<PC name>)/old versions  earlier copies, zipped, kept for 30 days

A file deleted here stays in "latest". Before a changed file replaces its copy, the copy is kept in
"old versions": the first time it changes each day, and every time the file got smaller (rows were lost).
It needs Google Drive for Desktop. These folders must not also be synced by the Drive app itself.

python drive_backup.py   makes one backup now
"""
import os
import re
import shutil
import string
import sys
import threading
import time
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent
FOLDERS = ("master", "collections", "collections reviews")
SKIP_DIRS = {"debug", "__pycache__"}
CHECK_SECONDS = 60
KEEP_DAYS = 30
BIG_BYTES, BIG_GAP = 5 * 2**20, 600  # a big file is uploaded whole each time, so at most every 10 minutes

_last_copy = {}


def my_drive():
    """The My Drive folder of Google Drive for Desktop, or None when the app is not running."""
    if os.environ.get("BOT_DRIVE_DIR"):
        path = Path(os.environ["BOT_DRIVE_DIR"])
        return path if path.is_dir() else None
    for letter in "G" + string.ascii_uppercase:
        root = Path(f"{letter}:/")
        try:
            if (root / "My Drive").is_dir() and (root / ".shortcut-targets-by-id").exists():
                return root / "My Drive"
        except OSError:
            continue
    return None


def backup_dir():
    drive = my_drive()
    name = re.sub(r"[^\w-]+", "-", os.environ.get("COMPUTERNAME") or "PC")
    return drive / f"Final Bot Backup ({name})" if drive else None


def _skip(name):
    return name.startswith("~$") or name == ".lock" or name.endswith((".tmp", "_writing.csv"))


def _files():
    for top in FOLDERS:
        for folder, dirs, names in os.walk(ROOT / top):
            dirs[:] = [name for name in dirs if name not in SKIP_DIRS]
            for name in names:
                if not _skip(name):
                    yield Path(folder) / name


def _keep_old(copy, relative, versions, smaller):
    """Zip the copy that is about to be replaced. True when it was kept."""
    day = versions / date.today().isoformat() / relative.parent
    dest = day / f"{relative.name}.zip"
    if dest.exists():
        if not smaller:
            return False  # today's first version is already there
        stamp, number = f"{relative.name} {datetime.now():%H-%M-%S}", 1
        dest = day / f"{stamp}.zip"
        while dest.exists():  # an old version is never overwritten
            number += 1
            dest = day / f"{stamp} ({number}).zip"
    day.mkdir(parents=True, exist_ok=True)
    part = dest.with_name(dest.name + ".tmp")
    with zipfile.ZipFile(part, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.write(copy, relative.name)
    os.replace(part, dest)
    return True


def _back_up_file(source, base):
    """Returns (copied, old version kept)."""
    info = source.stat()
    relative = source.relative_to(ROOT)
    copy = base / "latest" / relative
    old = copy.stat() if copy.is_file() else None
    if old and old.st_size == info.st_size and abs(old.st_mtime - info.st_mtime) < 2:
        return False, False
    now = time.time()
    if now - info.st_mtime < 5:  # probably still being written, the next round takes it
        return False, False
    if old and info.st_size > BIG_BYTES and now - _last_copy.get(relative, 0) < BIG_GAP:
        return False, False
    copy.parent.mkdir(parents=True, exist_ok=True)
    part = copy.with_name(copy.name + ".tmp")
    shutil.copy2(source, part)
    after = source.stat()
    if (after.st_size, after.st_mtime_ns) != (info.st_size, info.st_mtime_ns):
        part.unlink()
        return False, False
    kept = bool(old) and _keep_old(copy, relative, base / "old versions", info.st_size < old.st_size)
    os.replace(part, copy)
    _last_copy[relative] = now
    return True, kept


def _remove_expired(versions):
    if not versions.is_dir():
        return
    limit = date.today() - timedelta(days=KEEP_DAYS)
    for folder in versions.iterdir():
        try:
            expired = date.fromisoformat(folder.name) < limit
        except ValueError:
            continue  # not a folder this file made
        if expired:
            shutil.rmtree(folder, ignore_errors=True)


def run_once(log=print):
    """Back up what changed. Returns the number of files copied, or None when Drive is not available."""
    base = backup_dir()
    if base is None:
        return None
    copied = kept = 0
    for source in _files():
        try:
            did_copy, did_keep = _back_up_file(source, base)
        except FileNotFoundError:
            continue  # deleted a moment ago: the Drive copy stays
        except OSError as error:
            log(f"Drive backup: {source.name} will be tried again ({error})")
            continue
        copied += did_copy
        kept += did_keep
    _remove_expired(base / "old versions")
    if copied:
        log(f"Drive backup: {copied} file(s) copied, {kept} old version(s) kept")
    return copied


def _loop():
    available = True
    while True:
        try:
            found = run_once() is not None
            if found != available:
                print("Drive backup: running again" if found
                      else "Drive backup: Google Drive is not running on this PC, so no backup is made")
            available = found
        except Exception as error:
            print(f"Drive backup: {error}")
        time.sleep(CHECK_SECONDS)


def start():
    threading.Thread(target=_loop, name="drive-backup", daemon=True).start()


if __name__ == "__main__":
    if run_once() is None:
        sys.exit("Google Drive for Desktop was not found. Open it, sign in, then try again.")
    print(f"Backup folder: {backup_dir()}")
