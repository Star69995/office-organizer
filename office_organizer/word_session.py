"""Word side: the actions, applied through COM (see com_session.ComSession for the threading)."""

import difflib
import hashlib
import os
from typing import Callable

import pywintypes
import win32com.client

from . import text_rules
from .com_session import Action, ComSession, UserError

_WD_NO_PROTECTION = -1

# (action, the text rule it applies to each paragraph)
_RULES: dict[str, Callable[[str], str]] = {
    "delete_dates": text_rules.remove_dates,
    "delete_dates_generic": text_rules.remove_dates_generic,
    "arrange_punctuation": text_rules.arrange_punctuation,
}


def _utf16_units(text: str) -> list[bytes]:
    """Split text into UTF-16 code units - the unit Word uses for positions."""
    data = text.encode("utf-16-le", "surrogatepass")
    return [data[i : i + 2] for i in range(0, len(data), 2)]


def _digest(text: str) -> str:
    return hashlib.sha1(text.encode("utf-16-le", "surrogatepass")).hexdigest()


class WordSession(ComSession):
    id = "word"
    name = "וורד"
    noun = "המסמך"
    empty_text = "עוד לא נבחר מסמך"
    connected_text = "המסמך מחובר"
    active_label = "המסמך הפתוח בוורד"
    file_types = ("מסמכי וורד (*.docx;*.doc)", "כל הקבצים (*.*)")
    extensions = (".docx", ".doc")
    actions = [
        Action("delete_dates", "הסרת תאריכים",
               "מוחק את התאריך והשעה מתחילת כל הודעה (ייצוא וואטסאפ).", "calendar-x"),
        Action("delete_dates_generic", "הסרת תאריכים - מקיף",
               "כמו הקודם, אבל מזהה עוד סגנונות: שעה לפני תאריך, מפרידים שונים, 12/24 שעות.", "calendar-search"),
        Action("arrange_punctuation", "סידור פיסוק",
               "בלי רווח לפני פסיק ונקודה, רווח אחד אחריהם, ורווחים אחידים סביב מקף.", "type"),
    ]

    def __init__(self) -> None:
        super().__init__()
        self._doc = None

    def _identity(self) -> dict | None:
        if self._doc is None:
            return None
        try:
            return {"name": self._doc.Name, "path": self._doc.FullName}
        except pywintypes.com_error:
            self._doc = None
            return None

    def open_path(self, path: str) -> dict:
        def work():
            normalized = os.path.normpath(path)
            if not os.path.isfile(normalized):
                raise UserError("הקובץ לא נמצא.")
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = True
            self._doc = word.Documents.Open(normalized)
            self._last = None
            return self._info_now()
        return self._run(work)

    def attach_active(self) -> dict:
        def work():
            try:
                word = win32com.client.GetActiveObject("Word.Application")
            except pywintypes.com_error:
                raise UserError("וורד לא פתוח כרגע.") from None
            if word.Documents.Count == 0:
                raise UserError("אין מסמך פתוח בוורד.")
            doc = word.ActiveDocument
            if self._doc is None or self._doc.FullName != doc.FullName:
                self._last = None
            self._doc = doc
            return self._info_now()
        return self._run(work)

    # --- actions --------------------------------------------------------------------------------

    def run_action(self, action_id: str, options: dict) -> dict:
        rule = _RULES.get(action_id)
        if rule is None:
            raise UserError("פעולה לא מוכרת.")
        title = next(a.title for a in self.actions if a.id == action_id)
        return self._run(self._rewrite_paragraphs, title, rule)

    def _require_doc(self):
        if self._identity() is None:
            raise UserError("לא נבחר מסמך, או שהמסמך נסגר.")
        doc = self._doc
        if doc.ReadOnly or doc.ProtectionType != _WD_NO_PROTECTION:
            raise UserError("המסמך נעול לעריכה (קריאה בלבד או מוגן).")
        return doc

    def _rewrite_paragraphs(self, title: str, rule: Callable[[str], str]) -> dict:
        doc = self._require_doc()
        app = doc.Application
        before = _digest(doc.Content.Text)
        changed = skipped = 0
        screen_updating = app.ScreenUpdating
        app.ScreenUpdating = False
        # One undo step in Word for the whole action (Word 2010+; older versions just skip this).
        record = getattr(app, "UndoRecord", None)
        try:
            if record is not None:
                record.StartCustomRecord(title)
        except pywintypes.com_error:
            record = None
        try:
            # Backwards, so offsets of paragraphs not yet visited stay valid.
            for paragraph in reversed(doc.Paragraphs):
                old = paragraph.Range.Text.rstrip("\r\x07")  # the end mark is never touched
                if not old:
                    continue
                new = rule(old)
                if new == old:
                    continue
                if self._apply_text_edits(doc, paragraph, old, new):
                    changed += 1
                else:
                    skipped += 1
        finally:
            if record is not None:
                try:
                    record.EndCustomRecord()
                except pywintypes.com_error:
                    pass
            app.ScreenUpdating = screen_updating
        self._last = {"title": title, "undo": lambda: self._undo_to(doc, before)} if changed else None
        return {"changed": changed, "skipped": skipped, "undo": title if changed else None}

    def _undo_to(self, doc, before_digest: str) -> None:
        """Undo Word's last step, but only if that gives back the text from before our action."""
        if not doc.Undo(1) or _digest(doc.Content.Text) != before_digest:
            doc.Redo(1)  # something else was done since: put it back, don't undo someone else's work
            raise UserError("בוצעה פעולה אחרת במסמך מאז, אז לא ביטלתי. אפשר לבטל בוורד עם Ctrl+Z.")

    @staticmethod
    def _apply_text_edits(doc, paragraph, old_text: str, new_text: str) -> bool:
        """
        Turn old_text (the paragraph's text, without its end mark) into new_text by changing
        only the characters that differ, right inside the document.

        Assigning to paragraph.Range.Text replaces the whole paragraph and gives all of it the
        formatting of its first character (e.g. everything turns bold). Editing just the
        differing spans keeps the formatting of the rest.

        Returns False (and leaves the paragraph untouched) if the text can't be mapped safely
        onto document positions (fields, inline pictures, ...).
        """
        old_units = _utf16_units(old_text)
        new_units = _utf16_units(new_text)
        start = paragraph.Range.Start
        if doc.Range(start, start + len(old_units)).Text != old_text:
            return False
        matcher = difflib.SequenceMatcher(None, old_units, new_units, autojunk=False)
        for tag, i1, i2, j1, j2 in reversed(matcher.get_opcodes()):
            if tag == "equal":
                continue
            replacement = b"".join(new_units[j1:j2]).decode("utf-16-le", "surrogatepass")
            doc.Range(start + i1, start + i2).Text = replacement
        return True
