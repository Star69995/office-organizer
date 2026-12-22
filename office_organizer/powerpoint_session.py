"""PowerPoint side: resize / center the selected picture."""

import logging
import os

import pywintypes
import win32com.client

from . import diag
from .com_session import Action, ComSession, UserError
from .geometry import centered, cm_to_points

log = logging.getLogger("powerpoint")

_PP_SELECTION_SHAPES = 2


class PowerPointSession(ComSession):
    id = "powerpoint"
    prog_id = "PowerPoint.Application"
    exe_name = "POWERPNT.EXE"
    name = "פאוורפוינט"
    noun = "המצגת"
    empty_text = "עוד לא נבחרה מצגת"
    connected_text = "המצגת מחוברת"
    active_label = "המצגת הפתוחה בפאוורפוינט"
    file_types = ("מצגות (*.pptx;*.ppt)", "כל הקבצים (*.*)")
    extensions = (".pptx", ".ppt")
    actions = [
        Action("change_image_height", "שינוי גובה התמונה",
               "קובע לתמונה המסומנת את הגובה שבשדה (בס\"מ). הרוחב משתנה ביחס, אם הפרופורציות נעולות.", "move-vertical"),
        Action("change_image_width", "שינוי רוחב התמונה",
               "קובע לתמונה המסומנת את הרוחב שבשדה (בס\"מ). הגובה משתנה ביחס, אם הפרופורציות נעולות.", "move-horizontal"),
    ]

    def __init__(self) -> None:
        super().__init__()
        self._pres = None

    def _identity(self) -> dict | None:
        if self._pres is None:
            return None
        try:
            return {"name": self._pres.Name, "path": self._pres.FullName}
        except pywintypes.com_error:
            self._pres = None
            return None

    def open_path(self, path: str) -> dict:
        def work():
            normalized = os.path.normpath(path)
            if not os.path.isfile(normalized):
                raise UserError("הקובץ לא נמצא.")
            log.info("opening %s", diag.describe_path(normalized))
            app = win32com.client.Dispatch("PowerPoint.Application")
            log.info("PowerPoint started: version=%s build=%s", app.Version, app.Build)
            self._pres = app.Presentations.Open(normalized)
            self._last = None
            return self._info_now()
        return self._run(work)

    def attach_active(self) -> dict:
        def work():
            app = self._running_app()
            count = app.Presentations.Count
            log.info("PowerPoint is running: version=%s build=%s presentations=%s", app.Version, app.Build, count)
            if count == 0:
                raise self._no_document(app, "אין מצגת פתוחה בפאוורפוינט.")
            try:
                pres = app.ActivePresentation
            except pywintypes.com_error as e:
                log.warning("ActivePresentation failed (hresult=%s), using the first open presentation", e.args[0] if e.args else "?")
                pres = app.Presentations(1)
            if self._pres is None or self._pres.FullName != pres.FullName:
                self._last = None
            self._pres = pres
            return self._info_now()
        return self._run(work)

    def run_action(self, action_id: str, options: dict) -> dict:
        if action_id not in ("change_image_height", "change_image_width"):
            raise UserError("פעולה לא מוכרת.")
        title = next(a.title for a in self.actions if a.id == action_id)
        return self._run(self._resize, action_id, title, options)

    def _selected_picture(self):
        if self._identity() is None:
            raise UserError("לא נבחרה מצגת, או שהיא נסגרה.")
        try:
            selection = self._pres.Windows(1).Selection
            if selection.Type != _PP_SELECTION_SHAPES:
                raise UserError("סמנו תמונה בשקופית ונסו שוב.")
            return selection.ShapeRange(1)
        except pywintypes.com_error:
            raise UserError("סמנו תמונה בשקופית ונסו שוב.") from None

    def _resize(self, action_id: str, title: str, options: dict) -> dict:
        key = "height" if action_id == "change_image_height" else "width"
        try:
            target_cm = float(options[key])
            if target_cm <= 0:
                raise ValueError
        except (KeyError, TypeError, ValueError):
            raise UserError("הגודל חייב להיות מספר גדול מאפס (בס\"מ).") from None
        shape = self._selected_picture()
        before = (shape.Left, shape.Top, shape.Width, shape.Height)
        if key == "height":
            shape.Height = cm_to_points(target_cm)
        else:
            shape.Width = cm_to_points(target_cm)
        if options.get("centerH"):
            shape.Left = centered(self._pres.PageSetup.SlideWidth, shape.Width)
        if options.get("centerV"):
            shape.Top = centered(self._pres.PageSetup.SlideHeight, shape.Height)
        after = (shape.Left, shape.Top, shape.Width, shape.Height)
        self._last = {"title": title, "undo": lambda: self._restore(shape, before, after)}
        return {"changed": 1, "skipped": 0, "undo": title}

    @staticmethod
    def _restore(shape, before: tuple, after: tuple) -> None:
        """Put the picture back - but only if it still has the geometry we left it with."""
        try:
            now = (shape.Left, shape.Top, shape.Width, shape.Height)
        except pywintypes.com_error:
            raise UserError("התמונה כבר לא קיימת.") from None
        if any(abs(a - b) > 0.5 for a, b in zip(now, after)):
            raise UserError("התמונה שונתה מאז, אז לא ביטלתי.")
        lock = shape.LockAspectRatio
        shape.LockAspectRatio = 0  # restore all four numbers exactly, whatever the lock says
        shape.Width, shape.Height, shape.Left, shape.Top = before[2], before[3], before[0], before[1]
        shape.LockAspectRatio = lock
