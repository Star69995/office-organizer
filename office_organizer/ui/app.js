"use strict";

// --- bridge ---------------------------------------------------------------------------------
// In the real app, window.pywebview.api talks to Python. In a plain browser (?mock) we fake it,
// so the page can be developed and screenshotted without Office.
const MOCK = !window.pywebview && /[?&]mock\b/.test(location.search);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function mockApi() {
  const q = new URLSearchParams(location.search);
  const docs = { word: null, powerpoint: null };
  const undo = { word: null, powerpoint: null };
  if (q.has("doc")) docs.word = { name: "שחר פנקס.docx", path: "C:\\Users\\Mom\\Documents\\שחר פנקס.docx", undo: q.has("undo") ? "סידור פיסוק" : null };
  if (q.has("ppt")) docs.powerpoint = { name: "הרצאה.pptx", path: "D:\\מצגות\\הרצאה.pptx", undo: null };
  const update = q.get("update");
  const ok = (data) => ({ ok: true, data });
  const sample = { word: { name: "פרוטוקול ישיבה.docx", path: "D:\\עבודה\\פרוטוקול ישיבה.docx" }, powerpoint: { name: "הרצאה.pptx", path: "D:\\מצגות\\הרצאה.pptx" } };
  const titles = { delete_dates: "הסרת תאריכים", delete_dates_generic: "הסרת תאריכים - מקיף", arrange_punctuation: "סידור פיסוק", change_image_height: "שינוי גובה התמונה", change_image_width: "שינוי רוחב התמונה" };
  return {
    bootstrap: async () => ok({
      version: "0.3.0",
      apps: [
        { id: "word", name: "וורד", noun: "המסמך", emptyText: "עוד לא נבחר מסמך", connectedText: "המסמך מחובר", activeLabel: "המסמך הפתוח בוורד", doc: docs.word, actions: [
          { id: "delete_dates", icon: "calendar-x", title: "הסרת תאריכים", description: "מוחק את התאריך והשעה מתחילת כל הודעה (ייצוא וואטסאפ)." },
          { id: "delete_dates_generic", icon: "calendar-search", title: "הסרת תאריכים - מקיף", description: "כמו הקודם, אבל מזהה עוד סגנונות: שעה לפני תאריך, מפרידים שונים, 12/24 שעות." },
          { id: "arrange_punctuation", icon: "type", title: "סידור פיסוק", description: "בלי רווח לפני פסיק ונקודה, רווח אחד אחריהם, ורווחים אחידים סביב מקף." } ] },
        { id: "powerpoint", name: "פאוורפוינט", noun: "המצגת", emptyText: "עוד לא נבחרה מצגת", connectedText: "המצגת מחוברת", activeLabel: "המצגת הפתוחה בפאוורפוינט", doc: docs.powerpoint, actions: [
          { id: "change_image_height", icon: "move-vertical", title: "שינוי גובה התמונה", description: "קובע לתמונה המסומנת את הגובה שבשדה (בס\"מ). הרוחב משתנה ביחס, אם הפרופורציות נעולות." },
          { id: "change_image_width", icon: "move-horizontal", title: "שינוי רוחב התמונה", description: "קובע לתמונה המסומנת את הרוחב שבשדה (בס\"מ). הגובה משתנה ביחס, אם הפרופורציות נעולות." } ] },
      ],
      update: update ? { status: update, current: "0.3.0", latest: "0.3.0", notes: "- ממשק חדש", error: "אין חיבור לאינטרנט" } : { status: "uptodate", current: "0.3.0" },
      settings: { updateMode: "auto" },
    }),
    refresh: async (app) => ok(docs[app]),
    use_active: async (app) => { await sleep(300); docs[app] = { ...sample[app], undo: null }; return ok(docs[app]); },
    pick_file: async (app) => { await sleep(300); docs[app] = { ...sample[app], undo: null }; return ok(docs[app]); },
    run_action: async (app, id) => { await sleep(900); undo[app] = titles[id]; return ok({ changed: id === "arrange_punctuation" ? 10 : 87, skipped: 0, undo: titles[id] }); },
    undo: async (app) => { await sleep(400); undo[app] = null; return ok({ ...docs[app], undo: null }); },
    open_folder: async () => ok(null),
    check_update: async () => { setTimeout(() => window.__onUpdate({ status: "uptodate", current: "0.3.0" }), 700); return ok(null); },
    set_update_mode: async (m) => ok({ updateMode: m }),
    restart_now: async () => ok(null),
    diag_copy: async () => { await sleep(300); return ok({ chars: 18420 }); },
    diag_save: async () => { await sleep(300); return ok({ name: "OfficeOrganizer-report-20261222-101500.txt" }); },
    diag_open_folder: async () => ok(null),
    log_client: async () => ok(null),
  };
}
const bridge = MOCK ? mockApi() : null;
const api = new Proxy({}, { get: (_, name) => (...args) => (bridge || window.pywebview.api)[name](...args) });

// --- helpers --------------------------------------------------------------------------------
const $ = (id) => document.getElementById(id);
const icon = (name) => `<svg viewBox="0 0 24 24" aria-hidden="true"><use href="#i-${name}"/></svg>`;
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function toast(text, kind = "ok") {
  const el = document.createElement("div");
  el.className = `toast ${kind}`;
  el.setAttribute("role", kind === "err" ? "alert" : "status");
  el.innerHTML = icon(kind === "err" ? "alert" : "check") + `<span>${esc(text)}</span>`;
  $("toasts").append(el);
  setTimeout(() => el.remove(), kind === "err" ? 7000 : 3500);
}

/** Calls the API; shows the error as a toast and returns null on failure. */
async function call(name, ...args) {
  const res = await api[name](...args);
  if (!res.ok) { toast(res.error, "err"); return null; }
  return res.data;
}

// --- state ----------------------------------------------------------------------------------
let apps = [];        // [{id, name, noun, activeLabel, actions, doc}]
let current = null;   // the app whose tab is open
let busy = false;
const app = () => apps.find((a) => a.id === current);

function renderApp() {
  const a = app();
  document.querySelectorAll(".tab").forEach((t) => t.setAttribute("aria-selected", t.dataset.id === a.id));
  $("doc-title-text").textContent = a.noun;
  $("doc-empty-text").textContent = a.emptyText;
  $("btn-active-text").textContent = a.activeLabel;
  $("ppt-options").hidden = a.id !== "powerpoint";
  $("actions").innerHTML = a.actions.map((x) => `
    <button class="action" type="button" data-id="${esc(x.id)}" disabled>
      <svg class="a-icon" viewBox="0 0 24 24" aria-hidden="true"><use href="#i-${esc(x.icon)}"/></svg>
      <span class="a-text"><span class="a-title">${esc(x.title)}</span><span class="a-desc">${esc(x.description)}</span><span class="a-result" hidden></span></span>
      <span class="a-go">${icon("play")}</span>
    </button>`).join("");
  renderDoc();
}

function renderDoc() {
  const a = app(), doc = a.doc;
  $("doc-empty").hidden = !!doc;
  $("doc-info").hidden = !doc;
  if (doc) { $("doc-name").textContent = doc.name; $("doc-path").textContent = doc.path; $("doc-path").title = doc.path; }
  const undo = doc && doc.undo;
  $("undo-desc").textContent = undo ? undo : "עוד לא בוצעה פעולה";
  syncDisabled();
}

function syncDisabled() {
  const a = app(), has = !!a.doc;
  document.querySelectorAll(".action:not(.ghost)").forEach((b) => (b.disabled = !has || (busy && !b.classList.contains("busy"))));
  $("btn-undo").disabled = busy || !(has && a.doc.undo);
  $("btn-folder").disabled = busy || !has;
  $("btn-active").disabled = $("btn-pick").disabled = busy;
}

function resultText({ changed, skipped }, id) {
  if (id.startsWith("change_image")) return "התמונה עודכנה";
  let t = changed === 0 ? "לא נמצא מה לשנות" : changed === 1 ? "שורה אחת עודכנה" : `${changed} שורות עודכנו`;
  if (skipped) t += ` (${skipped} דולגו - מכילות אובייקטים)`;
  return t;
}

function options() {
  return { height: $("opt-height").value, width: $("opt-width").value, centerH: $("opt-center-h").checked, centerV: $("opt-center-v").checked };
}

async function runAction(button) {
  if (busy) return;
  const a = app();
  busy = true; button.classList.add("busy"); syncDisabled();
  document.querySelectorAll(".a-result").forEach((r) => (r.hidden = true));
  const res = await call("run_action", a.id, button.dataset.id, options());
  busy = false; button.classList.remove("busy");
  if (res) {
    a.doc = { ...a.doc, undo: res.undo };
    const out = button.querySelector(".a-result");
    out.textContent = resultText(res, button.dataset.id);
    out.className = "a-result ok"; out.hidden = false;
    toast(resultText(res, button.dataset.id));
    renderDoc();
  } else {
    await refreshDoc(a); // the file may have been closed meanwhile
  }
}

async function refreshDoc(a) {
  const info = await api.refresh(a.id);
  if (info.ok) { a.doc = info.data; if (a.id === current) renderDoc(); }
}

async function connect(name) {
  if (busy) return;
  const a = app();
  busy = true; syncDisabled();
  const doc = await call(name, a.id);
  busy = false;
  if (doc) { a.doc = doc; toast(a.connectedText); }
  renderDoc();
}

async function undo() {
  if (busy) return;
  const a = app(), title = a.doc && a.doc.undo;
  busy = true; syncDisabled();
  const doc = await call("undo", a.id);
  busy = false;
  if (doc) { a.doc = doc; document.querySelectorAll(".a-result").forEach((r) => (r.hidden = true)); toast(`בוטל: ${title}`); }
  else await refreshDoc(a);
  renderDoc();
}

// --- updates --------------------------------------------------------------------------------
function renderUpdate(u) {
  const banner = $("update-banner"), status = $("update-status");
  banner.hidden = true; banner.className = "banner";
  const notes = u.notes ? `<div class="b-notes">${esc(u.notes.replace(/^- /gm, "").split("\n").filter(Boolean).slice(0, 3).join(" | "))}</div>` : "";
  const texts = {
    idle: "", checking: "בודק עדכונים...", uptodate: "הגרסה מעודכנת",
    downloading: `מוריד עדכון ${u.latest || ""}...`,
    ready: `עודכן לגרסה ${u.latest}`, available: `גרסה ${u.latest} זמינה`,
    error: "בדיקת העדכון נכשלה",
  };
  status.textContent = texts[u.status] || "";
  status.title = u.status === "error" ? u.error || "" : "";
  if (u.status === "ready") {
    banner.className = "banner ok"; banner.hidden = false;
    banner.innerHTML = `${icon("check")}<div class="b-text"><div class="b-title">הותקנה גרסה ${esc(u.latest)}</div>${notes}<div class="b-notes">תיכנס לתוקף בפתיחה הבאה.</div></div>
      <button class="btn primary" type="button" id="btn-restart">הפעלה מחדש</button>`;
    $("btn-restart").onclick = () => call("restart_now");
  } else if (u.status === "downloading" || u.status === "available") {
    banner.hidden = false;
    banner.innerHTML = `${icon("download")}<div class="b-text"><div class="b-title">${u.status === "downloading" ? "מוריד גרסה" : "גרסה"} ${esc(u.latest)}${u.status === "downloading" ? "..." : " זמינה"}</div>${notes}</div>`;
  }
  $("btn-check").disabled = u.status === "checking" || u.status === "downloading";
}
window.__onUpdate = renderUpdate;

// --- diagnostics ----------------------------------------------------------------------------
let diagOpener = null;
function openDiag() {
  diagOpener = document.activeElement;
  $("diag").hidden = false;
  $("diag-copy").focus();
}
function closeDiag() {
  $("diag").hidden = true;
  if (diagOpener) diagOpener.focus();
}
async function diagAction(button, name, doneText) {
  button.disabled = true;
  const res = await call(name);
  button.disabled = false;
  if (res) toast(typeof doneText === "function" ? doneText(res) : doneText);
}
function initDiag() {
  $("btn-diag").onclick = openDiag;
  $("diag-close").onclick = closeDiag;
  $("diag").addEventListener("click", (e) => { if (e.target === $("diag")) closeDiag(); });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !$("diag").hidden) closeDiag(); });
  $("diag-copy").onclick = (e) => diagAction(e.currentTarget, "diag_copy", "הדוח הועתק - אפשר להדביק בהודעה");
  $("diag-save").onclick = (e) => diagAction(e.currentTarget, "diag_save", (r) => `נשמר בשולחן העבודה: ${r.name}`);
  $("diag-folder").onclick = (e) => diagAction(e.currentTarget, "diag_open_folder", "התיקייה נפתחה");
}

// Errors in the page itself go to the same log as the Python side.
function reportClientError(text) {
  try { if (!MOCK && window.pywebview) window.pywebview.api.log_client("error", text); } catch (_) { /* nothing more to do */ }
}
window.addEventListener("error", (e) => reportClientError(`${e.message} at ${e.filename}:${e.lineno}:${e.colno}`));
window.addEventListener("unhandledrejection", (e) => reportClientError(`unhandled rejection: ${e.reason && (e.reason.stack || e.reason)}`));

// --- init -----------------------------------------------------------------------------------
function switchTo(id) {
  if (busy || id === current) return;
  current = id;
  renderApp();
  refreshDoc(app());
}

async function init() {
  const boot = await call("bootstrap");
  if (!boot) return;
  apps = boot.apps;
  // Open on the tab that already has a file; else the first.
  current = (apps.find((a) => a.doc) || apps[0]).id;
  $("version").textContent = `גרסה ${boot.version}`;
  $("tabs").innerHTML = apps.map((a) => `<button class="tab" role="tab" type="button" data-id="${esc(a.id)}">${esc(a.name)}</button>`).join("");
  $("tabs").addEventListener("click", (e) => { const t = e.target.closest(".tab"); if (t) switchTo(t.dataset.id); });
  initDiag();
  renderApp();
  renderUpdate(boot.update);
  $("auto-update").checked = boot.settings.updateMode === "auto";

  $("actions").addEventListener("click", (e) => { const b = e.target.closest(".action"); if (b) runAction(b); });
  $("btn-active").onclick = () => connect("use_active");
  $("btn-pick").onclick = () => connect("pick_file");
  $("btn-undo").onclick = undo;
  $("btn-folder").onclick = () => call("open_folder", current);
  $("btn-check").onclick = async () => { renderUpdate({ status: "checking" }); await call("check_update"); };
  $("auto-update").onchange = (e) => call("set_update_mode", e.target.checked ? "auto" : "manual");

  // Drag a file onto the window (the drop itself is handled in Python: only it sees the real path).
  let depth = 0;
  window.addEventListener("dragenter", (e) => { e.preventDefault(); depth++; $("drop").hidden = false; });
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("dragleave", () => { if (--depth <= 0) { depth = 0; $("drop").hidden = true; } });
  window.addEventListener("drop", (e) => { e.preventDefault(); depth = 0; $("drop").hidden = true; }, true);
  window.addEventListener("focus", () => { if (app().doc && !busy) refreshDoc(app()); });
}
// Called from Python when a file was dropped on the window.
window.__onDropped = (res) => {
  if (!res.ok) return toast(res.error, "err");
  const a = apps.find((x) => x.id === res.app);
  a.doc = res.data; current = a.id; renderApp(); toast(a.connectedText);
};

if (MOCK || window.pywebview) init();
else window.addEventListener("pywebviewready", init);
