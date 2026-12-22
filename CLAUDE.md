# Office Organizer - notes for Claude

Windows desktop tool (Python + pywebview, Hebrew RTL UI) that tidies Word documents and PowerPoint pictures through COM. Self-updates from GitHub releases like the Backuper app.

## Layout
- `app.py` - entry; creates the pywebview window, `Api` as `js_api`.
- `office_organizer/com_session.py` - `ComSession` base: one dedicated worker thread per Office app (COM objects belong to one thread; never touch `_doc`/`_pres` from another), `UserError` (Hebrew message shown as is), `Action`, the shared undo plumbing (`_last` = what the last action did + a callable that reverses it; `info()` reports `undo` = its title).
- `word_session.py` / `powerpoint_session.py` - the two apps. To add a third app: subclass `ComSession`, register it in `Api.__init__`; the UI builds its tab and action list from `bootstrap`.
  - Attaching to what the user already has open (`ComSession._running_app` / `_no_document`) never just says "not open": it logs the HRESULT, and tells apart Office running with different elevation (ROT not visible), Protected View (the doc isn't in `Documents`), and truly not running. Use them for any new app.
  - Word: text actions are rules in `text_rules.py` (pure, unit-tested) applied by `_apply_text_edits` (changes only the differing characters, so formatting survives - assigning `Range.Text` on a paragraph flattens it) inside one `UndoRecord`. Undo = `doc.Undo(1)` then verify the text hash equals the one from before the action; otherwise `Redo(1)` and refuse (never undo someone else's work).
  - PowerPoint: resizes/centers the selected picture (`geometry.py`, pure). Undo restores the saved geometry of that shape, refusing if it was changed since (PowerPoint's own undo stack isn't reachable over COM).
- `api.py` - what JS calls (first argument = app id); every method returns `{ok, data}` / `{ok:false, error}` via `_reply`. Heavy objects stay in `_underscore` attributes (pywebview exposes public ones). The DOM `drop` handler is registered in `start_background` (after the window exists; registering earlier deadlocks); dropped files go to the app whose `extensions` match.
- `diag.py` - the log + shareable report. `app.py` calls `diag.setup()` first (rotating `%APPDATA%\OfficeOrganizer\logs\office-organizer.log`, excepthooks, faulthandler -> `crash.log`, environment block: Windows, WebView2, Word/PowerPoint COM registration, Click-to-Run, admin) and imports webview/Api inside `run()` so a startup failure is logged and shown (`diag.fatal`). `api._reply` logs every call/result/error; `ComSession._run` logs COM errors with HRESULT; the page reports its own errors through `api.log_client`. The report (UI: footer "דוח תקלות" modal) = environment + log tail, user profile masked; clipboard copy is capped at ~50k chars (chat limits), the file on the desktop is not. Never log document contents or file names: use `diag.describe_path`.
- `updater.py` - check/download/verify/swap. `PUBLIC_KEY` pairs with `~/.office-organizer/update.key` (never commit, never regenerate casually: copies in the field trust the public key). Running exe is renamed to `.old` and the new one put in place; nothing restarts by itself. 404 on `latest.json` (no release yet) = up to date.
- `office_organizer/ui/` - vanilla HTML/CSS/JS. `?mock` runs it in a plain browser with a fake bridge (use it for screenshots).
- `site/` - the public landing/download page (GitHub Pages at https://star69995.github.io/office-organizer/, deployed by `.github/workflows/pages.yml` on pushes that touch `site/`). Static HTML/CSS/JS, Hebrew RTL, no build step; `style.css` is the Backuper site's with a small block at the end for the portrait app screenshots. `app.js` fills the download buttons and the version list from the GitHub Releases API at runtime (download = the `OfficeOrganizer.exe` asset; `latest.json` is the updater's), so a release needs no site change. Preview: `python -m http.server 5240 --directory site`. When a product change lands (new/removed action, update or run flow, requirements), update the feature cards, FAQ and trust claims in the same pass; don't claim what the app doesn't do and don't announce a feature before its release is out. Screenshots in `site/img/` are headless-Chrome captures of `office_organizer/ui/index.html?mock&doc&undo` / `?mock&ppt` at 540x1010, scale 2, WebP (dark = `--force-dark-mode --enable-features=WebContentsForceDark`); `og.png` is a 1200x630 crop of the page itself (hero) - retake after visible UI or page changes.
- `scripts/` - `build.py` (PyInstaller onefile -> `dist/OfficeOrganizer.exe`), `release.py` (sign + `gh release create` to Star69995/office-organizer), `keygen.py`, `make_icon.py`.
- Version lives only in `office_organizer/version.py`. Settings: `%APPDATA%\OfficeOrganizer\settings.json`.

## Rules
- Never publish a release / create the GitHub repo without asking the user.
- UI text is Hebrew, verbal-noun labels for buttons ("הסרת תאריכים", not "הסר"); keep README in step with UI labels.
- Test Office behavior on copies of documents (live tests use Word/PowerPoint on this machine); close the documents and quit apps you opened.
- Web UI rules below apply to `office_organizer/ui/`.

## Web UI rules
- Use `-` (hyphen), never an em dash, in UI text.
- Minimum text size 12px; usable down to 320px width. Focusable fields need font-size 16px or larger.
- Center empty states, headers, standalone cards and call-to-action buttons unless long text / list rows / form labels.
- No emoji in UI - use SVG icons.
- Never use native `alert()`/`confirm()`/`prompt()` - build in-app modals/toasts.
- Open Graph meta tags: not for the app UI, but required on the public `site/` (already there; `og:image` is a real capture of the page, see above).
