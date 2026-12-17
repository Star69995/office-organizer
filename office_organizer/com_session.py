"""Shared base for the Office apps we drive over COM.

COM objects belong to the thread that created them, and the GUI calls us from arbitrary
threads, so each session runs all its Office work on one dedicated worker thread (`_run`).
"""

import os
import subprocess
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass

import pythoncom
import pywintypes

# com_error HRESULTs worth a specific message
_BUSY = (-2147418111, -2147417846)  # the app is busy / has a dialog open
_GONE = (-2147023174, -2147023170, -2147417848)  # RPC server unavailable / disconnected


class UserError(Exception):
    """An error whose message is meant to be shown to the user as is (Hebrew)."""


@dataclass(frozen=True)
class Action:
    id: str
    title: str
    description: str
    icon: str


def com_message(error: pywintypes.com_error) -> str:
    hresult = error.args[0] if error.args else 0
    if hresult in _BUSY:
        return "התוכנה עסוקה (אולי פתוח בה חלון דו-שיח). סגרו אותו ונסו שוב."
    if hresult in _GONE:
        return "התוכנה נסגרה. פתחו את הקובץ מחדש."
    detail = error.args[2][2] if len(error.args) > 2 and error.args[2] else ""
    return f"לא הצלחתי לבצע את הפעולה. {detail}".strip()


class ComSession:
    """One Office app (Word, PowerPoint). Subclasses set the class attributes and implement the verbs."""

    id = ""
    name = ""  # tab title
    noun = ""  # "המסמך" / "המצגת" (card title)
    empty_text = ""  # shown before a file is chosen
    connected_text = ""  # toast after connecting
    active_label = ""  # button that takes whatever is open in the app
    file_types: tuple[str, ...] = ()
    extensions: tuple[str, ...] = ()
    actions: list[Action] = []

    def __init__(self) -> None:
        self._pool = ThreadPoolExecutor(1, thread_name_prefix=self.id, initializer=pythoncom.CoInitialize)
        self._last: dict | None = None  # the last action we did: {"title", "undo": callable}

    def _run(self, fn, *args):
        """Run fn on the worker thread; COM errors become UserError."""
        def guarded():
            try:
                return fn(*args)
            except pywintypes.com_error as e:
                raise UserError(com_message(e)) from e
        return self._pool.submit(guarded).result()

    # --- to implement ---------------------------------------------------------------------------
    def _identity(self) -> dict | None:
        """{"name", "path"} of the connected file, or None (and forget it) if it's gone."""
        raise NotImplementedError

    def open_path(self, path: str) -> dict: raise NotImplementedError
    def attach_active(self) -> dict: raise NotImplementedError
    def run_action(self, action_id: str, options: dict) -> dict: raise NotImplementedError
    def _undo(self) -> None: raise NotImplementedError

    # --- common ---------------------------------------------------------------------------------
    def _info_now(self) -> dict:
        """The connected file + what can be undone (for code already on the worker thread)."""
        return {**self._identity(), "undo": self._last["title"] if self._last else None}

    def info(self) -> dict | None:
        def work():
            if self._identity() is None:
                self._last = None
                return None
            return self._info_now()
        return self._run(work)

    def undo(self) -> dict | None:
        def work():
            if self._identity() is None:
                raise UserError("לא נבחר קובץ, או שהוא נסגר.")
            if not self._last:
                raise UserError("אין מה לבטל.")
            last, self._last = self._last, None
            last["undo"]()
            return self._info_now()
        return self._run(work)

    def open_folder(self) -> None:
        def work():
            ident = self._identity()
            if ident is None:
                raise UserError("לא נבחר קובץ, או שהוא נסגר.")
            subprocess.Popen(["explorer", f"/select,{os.path.normpath(ident['path'])}"])
        self._run(work)

    def close(self) -> None:
        self._pool.shutdown(wait=False, cancel_futures=True)
