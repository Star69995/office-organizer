"""Self-update from GitHub releases (same idea as the Backuper app).

`scripts/release.py` builds the exe, signs it (ed25519, private key outside the repo) and
publishes it with a `latest.json`. Here we read that file, download the exe, check the
signature against the public key below, and swap it in place of the running exe. The running
copy keeps working (Windows lets a running exe be renamed); the new one starts next time.
Nothing is ever restarted by itself - the user chooses when ("restart now" or just later).
"""

import base64
import json
import logging
import os
import subprocess
import sys
import threading
import urllib.error
import urllib.request
from pathlib import Path
from typing import Callable

from nacl.exceptions import BadSignatureError
from nacl.signing import VerifyKey

from .version import __version__

log = logging.getLogger("updater")

REPO = "Star69995/office-organizer"
LATEST_URL = f"https://github.com/{REPO}/releases/latest/download/latest.json"
DOWNLOAD_PREFIX = f"https://github.com/{REPO}/releases/download/"
# Public half of the update-signing key (scripts/keygen.py). Replaced by keygen when run again.
PUBLIC_KEY = "dLIeejaGgxmI7qVMeMmz0gjekgBa1K/Ra7EQQCIVbnQ="

FIRST_CHECK_DELAY = 5  # seconds after start
CHECK_EVERY = 6 * 60 * 60
MAX_SIZE = 200 * 1024 * 1024
_UA = {"User-Agent": "office-organizer-updater"}


def parse_version(text: str) -> tuple[int, ...]:
    return tuple(int(p) for p in text.strip().lstrip("v").split("."))


def is_newer(candidate: str, current: str = __version__) -> bool:
    try:
        return parse_version(candidate) > parse_version(current)
    except ValueError:
        return False


def verify_signature(data: bytes, signature_b64: str, public_key_b64: str | None = None) -> bool:
    try:
        VerifyKey(base64.b64decode(public_key_b64 or PUBLIC_KEY)).verify(data, base64.b64decode(signature_b64))
        return True
    except (BadSignatureError, ValueError):
        return False


def exe_path() -> Path | None:
    """The installed exe, or None when running from source."""
    return Path(sys.executable) if getattr(sys, "frozen", False) else None


def cleanup_old() -> None:
    """Delete the previous exe left behind by the last update."""
    exe = exe_path()
    if exe:
        try:
            exe.with_name(exe.name + ".old").unlink(missing_ok=True)
        except OSError:
            pass


def restart() -> None:
    """Start the (updated) exe again. The caller closes the current window afterwards."""
    exe = exe_path()
    if exe:
        env = {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"}
        subprocess.Popen([str(exe)], env=env, close_fds=True)


class Updater:
    """Background checker. `state` is a small dict the UI renders; `on_change` pushes it."""

    def __init__(self, get_mode: Callable[[], str], on_change: Callable[[dict], None]):
        self._get_mode = get_mode
        self._on_change = on_change
        self._lock = threading.Lock()
        self._busy = False
        self.state: dict = {"status": "idle", "current": __version__}

    def _set(self, **kw) -> None:
        log.info("update state: %s", {k: v for k, v in kw.items() if k != "notes"})
        with self._lock:
            self.state = {**kw, "current": __version__}
            snapshot = dict(self.state)
        self._on_change(snapshot)

    def start(self) -> None:
        threading.Thread(target=self._loop, daemon=True).start()

    def _loop(self) -> None:
        stop = threading.Event()
        stop.wait(FIRST_CHECK_DELAY)
        while True:
            if self._get_mode() == "auto" and self.state.get("status") != "ready":
                self.check(install=True)
            stop.wait(CHECK_EVERY)

    def check(self, install: bool) -> None:
        """Look for a newer release; with install=True also download and swap it in."""
        if self._busy:
            return
        self._busy = True
        try:
            self._set(status="checking")
            latest = self._fetch_latest()
            if latest is None or not is_newer(latest["version"]):
                self._set(status="uptodate")
                return
            version, notes = latest["version"], latest.get("notes", "")
            if self.state.get("status") == "ready" and self.state.get("latest") == version:
                self._set(**self.state)  # already swapped in, waiting for a restart
                return
            exe = exe_path()
            if exe is None or not install:
                # From source, or the user chose manual and only asked: say it exists.
                self._set(status="available", latest=version, notes=notes, canInstall=exe is not None)
                return
            self._set(status="downloading", latest=version, notes=notes)
            self._download_and_swap(latest, exe)
            self._set(status="ready", latest=version, notes=notes)
        except Exception as e:  # network down, bad signature, read-only folder...
            log.exception("update check failed")
            self._set(status="error", error=str(e) or e.__class__.__name__)
        finally:
            self._busy = False

    @staticmethod
    def _fetch_latest() -> dict | None:
        req = urllib.request.Request(LATEST_URL, headers=_UA)
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                latest = json.load(resp)
        except urllib.error.HTTPError as e:
            if e.code == 404:  # nothing published yet: not an error
                return None
            raise
        if not all(k in latest for k in ("version", "url", "signature")):
            raise ValueError("latest.json לא תקין")
        return latest

    @staticmethod
    def _download_and_swap(latest: dict, exe: Path) -> None:
        url = latest["url"]
        if not url.startswith(DOWNLOAD_PREFIX):
            raise ValueError("כתובת ההורדה לא מוכרת")
        req = urllib.request.Request(url, headers=_UA)
        with urllib.request.urlopen(req, timeout=60) as resp:
            if int(resp.headers.get("Content-Length") or 0) > MAX_SIZE:
                raise ValueError("הקובץ גדול מהצפוי")
            data = resp.read(MAX_SIZE + 1)
        if len(data) > MAX_SIZE or not verify_signature(data, latest["signature"]):
            raise ValueError("החתימה של העדכון לא תקינה - העדכון לא הותקן")
        new, old = exe.with_name(exe.name + ".new"), exe.with_name(exe.name + ".old")
        new.write_bytes(data)
        try:
            old.unlink(missing_ok=True)
            os.replace(exe, old)  # a running exe can be renamed, not overwritten
            try:
                os.replace(new, exe)
            except OSError:
                os.replace(old, exe)  # put the working copy back
                raise
        finally:
            new.unlink(missing_ok=True)
