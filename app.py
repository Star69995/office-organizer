"""Office Organizer - entry point."""

import logging
import os
import sys

from office_organizer import diag
from office_organizer.version import __version__

log = logging.getLogger("app")


def ui_path() -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "office_organizer", "ui", "index.html")


def run() -> None:
    # Imported here (not at the top) so an import failure on a machine missing something is logged and shown.
    import webview

    from office_organizer.api import Api

    api = Api()
    window = webview.create_window(
        f"מסדר המסמכים {__version__}",
        ui_path(),
        js_api=api,
        width=560,
        height=800,
        min_size=(360, 560),
        background_color="#f4f6fb",
    )
    api.attach(window)
    webview.start(api.start_background, icon=None)
    log.info("window closed")


def main() -> None:
    diag.setup()
    try:
        run()
    except Exception as e:
        diag.fatal("מסדר המסמכים לא הצליח להיפתח.", e)
        sys.exit(1)


if __name__ == "__main__":
    main()
