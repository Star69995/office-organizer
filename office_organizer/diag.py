"""Diagnostics: a rotating log file + a shareable report, so a failure on someone else's machine can be read.

The log lives in %APPDATA%\\OfficeOrganizer\\logs. It records what the app did (API calls, COM errors with
HRESULTs, tracebacks, JS errors) and the environment (Windows, WebView2, Office install). It never records
document contents; file paths are reduced to their extension and the user profile folder is masked in reports.
"""

import ctypes
import datetime
import faulthandler
import logging
import logging.handlers
import os
import platform
import re
import subprocess
import sys
import threading
import time
from pathlib import Path

from . import settings
from .version import __version__

LOG_NAME = "office-organizer.log"
CRASH_NAME = "crash.log"
CLIPBOARD_CHARS = 50_000  # chat apps cap a message (WhatsApp ~65k chars)
FILE_BYTES = 400_000
_FORMAT = "%(asctime)s %(levelname)-7s [%(threadName)s] %(name)s: %(message)s"

log = logging.getLogger("diag")
_crash_file = None  # kept open for faulthandler


def logs_dir() -> Path:
    path = settings.data_dir() / "logs"
    path.mkdir(parents=True, exist_ok=True)
    return path


def describe_path(path: str) -> str:
    """What we are willing to log about a user's file: its extension and where it lives, not its name."""
    p = os.path.normpath(path)
    kind = "network" if p.startswith("\\\\") else "local"
    return f"<{kind} {os.path.splitext(p)[1].lower() or 'no-ext'} file>"


def redact(text: str) -> str:
    """Mask the user profile folder (it contains the Windows user name)."""
    for var in ("USERPROFILE", "APPDATA", "LOCALAPPDATA"):
        value = os.environ.get(var)
        if value and len(value) > 3:
            text = re.sub(re.escape(value), f"%{var}%", text, flags=re.IGNORECASE)
    home = str(Path.home())
    if len(home) > 3:
        text = re.sub(re.escape(home), "%USERPROFILE%", text, flags=re.IGNORECASE)
    return text


def tail(path: Path, max_bytes: int) -> str:
    """The last max_bytes of a text file (from a line boundary), or '' if it can't be read."""
    try:
        with open(path, "rb") as f:
            f.seek(0, os.SEEK_END)
            size = f.tell()
            f.seek(max(0, size - max_bytes))
            data = f.read()
    except OSError:
        return ""
    text = data.decode("utf-8", "replace")
    if size > max_bytes and "\n" in text:
        text = text.split("\n", 1)[1]
    return text


# --- environment --------------------------------------------------------------------------------

def _safe(fn):
    try:
        return fn()
    except Exception as e:  # a probe must never break startup or the report
        return f"(unavailable: {e.__class__.__name__}: {e})"


def _reg(hive, key: str, name: str = "", view: int = 0):
    import winreg
    with winreg.OpenKey(hive, key, 0, winreg.KEY_READ | view) as k:
        return winreg.QueryValueEx(k, name)[0]


def _webview2_version() -> str:
    import winreg
    guid = r"\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    for hive, key, view in (
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node" + guid, 0),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE" + guid, 0),
        (winreg.HKEY_CURRENT_USER, r"Software" + guid, 0),
    ):
        try:
            return str(_reg(hive, key, "pv", view))
        except OSError:
            continue
    return "NOT FOUND (WebView2 runtime missing?)"


def _com_registration(prog_id: str) -> str:
    import winreg
    try:
        clsid = _reg(winreg.HKEY_CLASSES_ROOT, rf"{prog_id}\CLSID")
    except OSError:
        return "NOT REGISTERED (app not installed, or its COM registration is broken)"
    try:
        server = _reg(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32")
    except OSError:
        server = "(no LocalServer32)"
    try:
        cur = _reg(winreg.HKEY_CLASSES_ROOT, rf"{prog_id}\CurVer")
    except OSError:
        cur = "?"
    return f"{cur}; server={server}"


def _click_to_run() -> str:
    import winreg
    key = r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
    wanted = ("VersionToReport", "Platform", "ProductReleaseIds", "CDNBaseUrl", "UpdateChannel", "AudienceId")
    out = []
    for name in wanted:
        for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
            try:
                out.append(f"{name}={_reg(winreg.HKEY_LOCAL_MACHINE, key, name, view)}")
                break
            except OSError:
                continue
    return "; ".join(out) or "none (not Click-to-Run, or not installed)"


def is_admin() -> bool:
    return bool(ctypes.windll.shell32.IsUserAnAdmin())


def _package_version(name: str) -> str:
    from importlib import metadata
    try:
        return metadata.version(name)
    except metadata.PackageNotFoundError:
        return "?"


def _renderer() -> str:
    import webview
    return str(getattr(webview, "renderer", None) or "not started yet")


def environment_lines() -> list[str]:
    win = _safe(lambda: sys.getwindowsversion())
    return [
        f"Office Organizer {__version__}",
        f"Frozen exe: {bool(getattr(sys, 'frozen', False))}  exe: {sys.executable}",
        f"Python: {sys.version.split()[0]} ({platform.architecture()[0]})",
        f"Windows: {platform.platform()}  build={getattr(win, 'build', '?')}  machine={platform.machine()}",
        f"Running as administrator: {_safe(lambda: 'yes' if is_admin() else 'no')}",
        f"WebView2 runtime: {_safe(_webview2_version)}",
        f"Renderer in use: {_safe(_renderer)}",
        f"pywebview: {_safe(lambda: _package_version('pywebview'))}  pywin32: {_safe(lambda: _package_version('pywin32'))}",
        f"Word COM: {_safe(lambda: _com_registration('Word.Application'))}",
        f"PowerPoint COM: {_safe(lambda: _com_registration('PowerPoint.Application'))}",
        f"Office Click-to-Run: {_safe(_click_to_run)}",
        f"Locale: {os.environ.get('LANG') or _safe(lambda: __import__('locale').getlocale()[0])}",
    ]


# --- setup --------------------------------------------------------------------------------------

def setup() -> None:
    """Start logging to file and catch every kind of crash. Safe to call once, as early as possible."""
    global _crash_file
    root = logging.getLogger()
    if any(isinstance(h, logging.handlers.RotatingFileHandler) for h in root.handlers):
        return
    handler = logging.handlers.RotatingFileHandler(
        logs_dir() / LOG_NAME, maxBytes=500_000, backupCount=2, encoding="utf-8")
    handler.setFormatter(logging.Formatter(_FORMAT))
    root.addHandler(handler)
    root.setLevel(logging.INFO)

    def on_exception(exc_type, exc, tb):
        log.critical("Uncaught exception", exc_info=(exc_type, exc, tb))

    def on_thread_exception(args):
        log.critical("Uncaught exception in thread %s", args.thread and args.thread.name,
                     exc_info=(args.exc_type, args.exc_value, args.exc_traceback))

    sys.excepthook = on_exception
    threading.excepthook = on_thread_exception

    try:  # a native crash (access violation...) leaves a Python stack here
        crash = logs_dir() / CRASH_NAME
        if crash.exists() and crash.stat().st_size > 100_000:
            crash.unlink()
        _crash_file = open(crash, "a", encoding="utf-8")
        faulthandler.enable(_crash_file)
    except OSError:
        pass

    log.info("=" * 60)
    for line in environment_lines():
        log.info(line)


def fatal(message: str, exc: BaseException | None = None) -> None:
    """The app could not start: log it and tell the user where the log is (there may be no window at all)."""
    log.critical(message, exc_info=exc)
    try:
        text = (f"{message}\n\nנשמר דוח תקלה בתיקייה:\n{logs_dir()}\n\n"
                "אפשר לשלוח את הקובץ office-organizer.log משם.")
        ctypes.windll.user32.MessageBoxW(0, text, "מסדר המסמכים", 0x10)  # MB_ICONERROR
        open_folder(logs_dir())
    except Exception:
        pass


# --- the shareable report -----------------------------------------------------------------------

def build_report(max_chars: int | None = None) -> str:
    """Environment (fresh) + the log tail. With max_chars, the log is cut from the top to fit."""
    header = ["Office Organizer diagnostic report",
              f"Created: {datetime.datetime.now().isoformat(timespec='seconds')}", "", "== Environment =="]
    header += environment_lines()
    crash = tail(logs_dir() / CRASH_NAME, 8_000).strip()
    if crash:
        header += ["", "== Native crash log (tail) ==", crash]
    head = redact("\n".join(header)) + "\n\n== Activity log ==\n"
    budget = (max_chars - len(head)) if max_chars else FILE_BYTES
    body = redact(tail(logs_dir() / LOG_NAME, max(budget, 2_000)))
    if max_chars and len(body) > budget:
        body = body[-budget:].split("\n", 1)[-1]
    return head + body


def copy_text(text: str) -> None:
    import win32clipboard
    import win32con
    for attempt in range(5):  # another app may hold the clipboard for a moment
        try:
            win32clipboard.OpenClipboard()
            break
        except Exception:
            if attempt == 4:
                raise
            time.sleep(0.1)
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()


def desktop_dir() -> Path:
    buf = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(0, 0x10, 0, 0, buf) == 0 and buf.value:  # CSIDL_DESKTOPDIRECTORY
        return Path(buf.value)
    return logs_dir()


def save_report() -> Path:
    """Write the full report as a .txt on the desktop (easy to attach to a message) and return it."""
    name = f"OfficeOrganizer-report-{datetime.datetime.now():%Y%m%d-%H%M%S}.txt"
    path = desktop_dir() / name
    try:
        path.write_text(build_report(), encoding="utf-8")
    except OSError:
        path = logs_dir() / name
        path.write_text(build_report(), encoding="utf-8")
    return path


def process_running(exe_name: str) -> bool:
    """Is a process with this image name (e.g. WINWORD.EXE) running in any session of this user?"""
    out = subprocess.run(
        ["tasklist", "/FI", f"IMAGENAME eq {exe_name}", "/FO", "CSV", "/NH"],
        capture_output=True, text=True, timeout=10, creationflags=0x08000000,  # CREATE_NO_WINDOW
    ).stdout
    return exe_name.lower() in out.lower()


def open_folder(path: Path, select: bool = False) -> None:
    args = ["explorer", f"/select,{path}"] if select else ["explorer", str(path)]
    subprocess.Popen(args)
