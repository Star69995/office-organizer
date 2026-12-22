"""The object the web UI calls (window.pywebview.api.*). Every method returns
{"ok": True, "data": ...} or {"ok": False, "error": "<Hebrew message>"}.

Heavy objects are kept in underscore attributes: pywebview exposes every public attribute.
Most methods take the app id ("word" / "powerpoint") as their first argument.
"""

import functools
import json
import logging
import threading
import time

import webview

from . import diag, settings, updater
from .com_session import UserError
from .powerpoint_session import PowerPointSession
from .version import __version__
from .word_session import WordSession


log = logging.getLogger("api")
_BOOT_TIMEOUT = 20  # seconds the UI gets to call bootstrap before we say it never loaded


def _reply(fn):
    @functools.wraps(fn)
    def wrapper(self, *args):
        started = time.perf_counter()
        log.info("call %s%r", fn.__name__, args)
        try:
            data = {"ok": True, "data": fn(self, *args)}
            log.info("ok   %s (%d ms)", fn.__name__, (time.perf_counter() - started) * 1000)
            return data
        except UserError as e:
            log.warning("fail %s: %s", fn.__name__, e)
            return {"ok": False, "error": str(e)}
        except Exception as e:  # never let the UI hang on an unexpected error
            log.exception("unexpected error in %s", fn.__name__)
            return {"ok": False, "error": f"שגיאה לא צפויה: {e}. הפרטים נשמרו - אפשר לשלוח אותם דרך \"דוח תקלות\" בתחתית החלון."}
    return wrapper


class Api:
    def __init__(self) -> None:
        self._apps = {s.id: s for s in (WordSession(), PowerPointSession())}
        self._window = None
        self._booted = threading.Event()  # set when the UI asked for its first state
        self._settings = settings.load()
        self._updater = updater.Updater(lambda: self._settings["updateMode"], self._push_update)

    def attach(self, window) -> None:
        self._window = window

    def start_background(self) -> None:
        """Runs once the window is up (webview.start's callback, on its own thread)."""
        from webview.dom import DOMEventHandler

        log.info("window is up (renderer: %s)", getattr(webview, "renderer", "?"))
        self._window.events.loaded += lambda: log.info("page loaded")
        threading.Timer(_BOOT_TIMEOUT, self._check_booted).start()
        # A dropped file: only Python gets its real path (browsers hide it).
        self._window.dom.document.events.drop += DOMEventHandler(self._on_drop, True, True)
        updater.cleanup_old()
        self._updater.start()

    def _check_booted(self) -> None:
        if not self._booted.is_set():
            log.error("the UI did not start within %ds (blank window? old browser engine? script error)", _BOOT_TIMEOUT)

    def _push(self, js: str) -> None:
        if self._window is not None:
            try:
                self._window.evaluate_js(js)
            except Exception:
                pass  # window closing

    def _push_update(self, state: dict) -> None:
        self._push(f"window.__onUpdate && window.__onUpdate({json.dumps(state)})")

    def _on_drop(self, event) -> None:
        files = (event.get("dataTransfer") or {}).get("files") or []
        path = files[0].get("pywebviewFullPath") if files else None
        if not path:
            return
        app = next((a for a in self._apps.values() if path.lower().endswith(a.extensions)), None)
        log.info("file dropped: %s", diag.describe_path(path))
        if app is None:
            result = {"ok": False, "error": "זה לא קובץ וורד או פאוורפוינט."}
        else:
            try:
                result = {"ok": True, "app": app.id, "data": app.open_path(path)}
            except UserError as e:
                log.warning("drop failed: %s", e)
                result = {"ok": False, "error": str(e)}
            except Exception:
                log.exception("drop failed")
                result = {"ok": False, "error": "לא הצלחתי לפתוח את הקובץ. פרטים בדוח התקלות."}
        self._push(f"window.__onDropped({json.dumps(result)})")

    # --- state / files ------------------------------------------------------------------------

    @_reply
    def bootstrap(self):
        self._booted.set()
        return {
            "version": __version__,
            "apps": [
                {
                    "id": a.id, "name": a.name, "noun": a.noun, "emptyText": a.empty_text, "connectedText": a.connected_text,
                    "activeLabel": a.active_label,
                    "actions": [vars(x) for x in a.actions],
                    "doc": a.info(),
                }
                for a in self._apps.values()
            ],
            "update": self._updater.state,
            "settings": self._settings,
        }

    @_reply
    def refresh(self, app):
        return self._apps[app].info()

    @_reply
    def use_active(self, app):
        return self._apps[app].attach_active()

    @_reply
    def pick_file(self, app):
        session = self._apps[app]
        kind = getattr(webview, "FileDialog", None)
        dialog = kind.OPEN if kind else webview.OPEN_DIALOG
        chosen = self._window.create_file_dialog(dialog, file_types=session.file_types)
        return session.open_path(chosen[0]) if chosen else None  # None = cancelled

    @_reply
    def run_action(self, app, action_id, options):
        result = self._apps[app].run_action(action_id, options or {})
        log.info("result of %s: %s", action_id, {k: v for k, v in result.items() if k != "undo"})
        return result

    @_reply
    def undo(self, app):
        return self._apps[app].undo()

    @_reply
    def open_folder(self, app):
        self._apps[app].open_folder()

    # --- diagnostics --------------------------------------------------------------------------

    def log_client(self, level, message):
        """The page reports its own errors (script errors, failed startup) into the same log."""
        try:
            log.log(logging.ERROR if level == "error" else logging.INFO, "[ui] %s", str(message)[:2000])
        except Exception:
            pass

    @_reply
    def diag_copy(self):
        report = diag.build_report(diag.CLIPBOARD_CHARS)
        diag.copy_text(report)
        return {"chars": len(report)}

    @_reply
    def diag_save(self):
        path = diag.save_report()
        diag.open_folder(path, select=True)
        return {"name": path.name}

    @_reply
    def diag_open_folder(self):
        diag.open_folder(diag.logs_dir())

    # --- updates ------------------------------------------------------------------------------

    @_reply
    def check_update(self):
        threading.Thread(target=self._updater.check, args=(True,), daemon=True).start()

    @_reply
    def set_update_mode(self, mode):
        self._settings = {**self._settings, "updateMode": mode}
        settings.save(self._settings)
        self._settings = settings.load()
        return self._settings

    @_reply
    def restart_now(self):
        updater.restart()
        self._window.destroy()
