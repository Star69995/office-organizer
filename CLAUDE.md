# Office Organizer - notes for Claude

Windows desktop tool (Python + pywebview, Hebrew RTL UI) that tidies Word documents and PowerPoint pictures through COM. Self-updates from GitHub releases like the Backuper app.

## Layout
- `app.py` - entry; creates the pywebview window, `Api` as `js_api`.
- `office_organizer/com_session.py` - `ComSession` base: one dedicated worker thread per Office app (COM objects belong to one thread; never touch `_doc`/`_pres` from another), `UserError` (Hebrew message shown as is), `Action`, the shared undo plumbing (`_last` = what the last action did + a callable that reverses it; `info()` reports `undo` = its title).
- `word_session.py` / `powerpoint_session.py` - the two apps. To add a third app: subclass `ComSession`, register it in `Api.__init__`; the UI builds its tab and action list from `bootstrap`.
  - Word: text actions are rules in `text_rules.py` (pure, unit-tested) applied by `_apply_text_edits` (changes only the differing characters, so formatting survives - assigning `Range.Text` on a paragraph flattens it) inside one `UndoRecord`. Undo = `doc.Undo(1)` then verify the text hash equals the one from before the action; otherwise `Redo(1)` and refuse (never undo someone else's work).
  - PowerPoint: resizes/centers the selected picture (`geometry.py`, pure). Undo restores the saved geometry of that shape, refusing if it was changed since (PowerPoint's own undo stack isn't reachable over COM).
- `api.py` - what JS calls (first argument = app id); every method returns `{ok, data}` / `{ok:false, error}` via `_reply`. Heavy objects stay in `_underscore` attributes (pywebview exposes public ones). The DOM `drop` handler is registered in `start_background` (after the window exists; registering earlier deadlocks); dropped files go to the app whose `extensions` match.
- `updater.py` - check/download/verify/swap. `PUBLIC_KEY` pairs with `~/.office-organizer/update.key` (never commit, never regenerate casually: copies in the field trust the public key). Running exe is renamed to `.old` and the new one put in place; nothing restarts by itself. 404 on `latest.json` (no release yet) = up to date.
- `office_organizer/ui/` - vanilla HTML/CSS/JS. `?mock` runs it in a plain browser with a fake bridge (use it for screenshots).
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
- Open Graph meta tags only apply to public sites (not this app).
