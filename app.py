"""Office Organizer - entry point."""

import os
import sys

import webview

from office_organizer.api import Api
from office_organizer.version import __version__


def ui_path() -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "office_organizer", "ui", "index.html")


def main() -> None:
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


if __name__ == "__main__":
    main()
