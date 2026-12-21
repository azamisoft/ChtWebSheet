import { exportRagInWorker } from "./client.js";
import { ragBaseName } from "./export.js";
import { RAG_LANGUAGES, ragLanguage, ragLanguagePreference, ragMessage, ragPreferredLanguage } from "./messages.js";
import "./dialog.css";

const LANGUAGE_KEY = "cws.ragExport.language";
let closeCurrent;
// The interface language, which the CWS language menu sets on <html lang> (ja, en or zh-CN).
function interfaceLocale() {
  return document.documentElement.lang || "ja";
}
export function preferredLanguage() {
  let stored = null;
  try { stored = localStorage.getItem(LANGUAGE_KEY); } catch { /* Preferences are optional. */ }
  return ragPreferredLanguage(stored, interfaceLocale());
}
export function rememberLanguage(language) {
  try { localStorage.setItem(LANGUAGE_KEY, ragLanguagePreference(language, interfaceLocale())); } catch { /* Preferences are optional. */ }
}
// The File and Tools menu commands are interface copy, not part of a dialog: they are written in
// Japanese, the interface's source language, and the CWS localizer shows them in the interface
// language. A dialog's own language never changes them.
export function initRagExportMenu() {
  document.querySelectorAll("[data-rag-export-menu-label]").forEach((label) => { label.textContent = ragMessage("ja", "menu"); });
  document.querySelectorAll("[data-rag-batch-menu-label]").forEach((label) => {
    label.textContent = ragMessage("ja", "batchMenu");
    const button = label.closest("button");
    if (button) { button.title = label.textContent; button.setAttribute("aria-label", label.textContent); }
  });
}
export function closeRagExportDialog() { closeCurrent?.(); }
const escape = (value) => String(value).replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[char]);

// UI owns only destination and job state. The workbook and its saved/dirty state
// stay with the editor. The same worker/archive API accepts multiple books.
export function openRagExportDialog({ getModel, baseName, saveBlob, beforeOpen }) {
  if (!getModel()) return;
  closeCurrent?.();
  beforeOpen?.();
  const previousFocus = document.activeElement;
  let language = preferredLanguage(), fileHandle = null, controller;
  let busy = false, writing = false, closed = false, completed = false, location = "downloads";
  const overlay = document.createElement("div");
  overlay.id = "ragExportDialog";
  overlay.dataset.cwsNoTranslate = "";
  overlay.className = "excel-dialog-overlay";
  overlay.innerHTML = `<div class="excel-mini-dialog data-dialog save-as-dialog rag-export-dialog" role="dialog" aria-modal="true" aria-labelledby="ragExportTitle" data-dialog-chrome-enhanced="true">
    <div class="excel-mini-titlebar"><span id="ragExportTitle" data-rag-label="menu"></span><button type="button" class="dialog-chrome-close" data-rag-action="cancel">×</button></div>
    <div class="excel-mini-body data-dialog-body save-as-body">
      <aside class="save-as-places">${["downloads", "desktop", "documents", "computer"].map((place) => `<button type="button" class="save-as-place" data-rag-place="${place}"><span data-rag-label="${place}"></span></button>`).join("")}</aside>
      <section class="save-as-form">
        <label class="excel-dialog-field rag-export-language"><span data-rag-label="language"></span><select data-rag-language>${Object.entries(RAG_LANGUAGES).map(([id, name]) => `<option value="${id}">${name}</option>`).join("")}</select></label>
        <div class="save-as-location-row"><label for="ragExportLocation" data-rag-label="destination"></label><input id="ragExportLocation" readonly /><button type="button" class="excel-mini-button" data-rag-action="browse" data-rag-label="browse"></button></div>
        <div class="rag-export-files"><strong data-rag-label="files"></strong><div data-rag-files></div></div>
        <label class="excel-dialog-field"><span class="excel-dialog-caption" data-rag-label="filename"></span><input data-rag-filename value="${escape(ragBaseName(baseName))}.rag.zip" /></label>
        <div class="save-as-note" data-rag-label="description"></div>
        <div class="save-as-note" data-rag-label="fallback"></div>
        <div class="rag-export-status" role="status" aria-live="polite"></div>
      </section>
    </div>
    <div class="excel-mini-actions"><button type="button" class="excel-mini-button is-primary" data-rag-action="export" data-rag-label="export"></button><button type="button" class="excel-mini-button" data-rag-action="cancel" data-rag-label="cancel"></button></div>
  </div>`;
  const find = (selector) => overlay.querySelector(selector);
  const filename = find("[data-rag-filename]");
  const status = find(".rag-export-status");
  const t = (key, values) => ragMessage(language, key, values);
  const archiveName = () => `${ragBaseName(filename.value)}.rag.zip`;
  function refresh() {
    overlay.lang = language === "zh" ? "zh-CN" : language;
    overlay.querySelectorAll("[data-rag-label]").forEach((element) => { element.textContent = t(element.dataset.ragLabel); });
    overlay.querySelectorAll('[data-rag-action="cancel"]').forEach((button) => button.setAttribute("aria-label", t(completed ? "close" : "cancel")));
    if (completed) find('[data-rag-label="cancel"]').textContent = t("close");
    find("[data-rag-language]").value = language;
    find(".save-as-places").setAttribute("aria-label", t("destination"));
    find("#ragExportLocation").value = fileHandle?.name || t("browserDestination");
    overlay.querySelectorAll("[data-rag-place]").forEach((button) => button.classList.toggle("is-active", button.dataset.ragPlace === location));
    find("[data-rag-files]").innerHTML = ["jsonl", "md"].map((extension) => `<div><span>${escape(ragBaseName(filename.value))}.units.${extension}</span><small>${t(extension === "jsonl" ? "jsonl" : "markdown")}</small></div>`).join("");
  }
  function setBusy(value) {
    busy = value;
    overlay.querySelectorAll("input, select, [data-rag-place], [data-rag-action='browse'], [data-rag-action='export']").forEach((control) => { control.disabled = value; });
    overlay.setAttribute("aria-busy", String(value));
  }
  function close() {
    if (writing) return;
    closed = true;
    controller?.abort();
    document.removeEventListener("keydown", onKeyDown, true);
    overlay.remove();
    if (closeCurrent === close) closeCurrent = null;
    if (previousFocus?.isConnected) previousFocus.focus({ preventScroll: true });
  }
  async function browse(place = "computer") {
    if (!window.showSaveFilePicker) { status.textContent = t("pickerUnavailable"); return; }
    try {
      const handle = await window.showSaveFilePicker({ suggestedName: archiveName(), excludeAcceptAllOption: true,
        ...(place === "computer" ? {} : { startIn: place }), types: [{ description: "ZIP", accept: { "application/zip": [".zip"] } }] });
      if (closed) return;
      fileHandle = handle;
      filename.value = handle.name;
      location = place;
      status.textContent = "";
      refresh();
    } catch (error) { if (!closed && error.name !== "AbortError") status.textContent = t("pickerError", { error: error.message }); }
  }
  async function exportArchive() {
    if (busy) return;
    setBusy(true);
    completed = false;
    status.textContent = t("exporting");
    // Honor a filename chosen in the native picker, including its ZIP suffix.
    const name = fileHandle?.name || archiveName();
    try {
      controller = new AbortController();
      const result = await exportRagInWorker([{ model: getModel(), baseName: ragBaseName(name) }], { signal: controller.signal, options: { language } });
      if (closed) return;
      const summary = result.reports[0].summary;
      if (!summary.units) { status.textContent = t("empty"); return; }
      writing = true;
      overlay.querySelectorAll('[data-rag-action="cancel"]').forEach((button) => { button.disabled = true; });
      await saveBlob(new Blob([result.buffer], { type: "application/zip" }), name, fileHandle);
      completed = true;
      status.textContent = `${t("complete", { name })}\n${t("summary", summary)}${summary.regions || summary.lines || summary.images || summary.cells ? `\n${t("review", summary)}` : ""}`;
    } catch (error) {
      if (!closed && error.name !== "AbortError") status.textContent = t("failed", { error: error.message });
    } finally {
      writing = false;
      controller = null;
      if (!closed) { setBusy(false); overlay.querySelectorAll('[data-rag-action="cancel"]').forEach((button) => { button.disabled = false; }); refresh(); }
    }
  }
  overlay.addEventListener("click", (event) => {
    const button = event.target.closest("button");
    if (!button) return;
    if (button.dataset.ragAction === "cancel") close();
    if (button.dataset.ragAction === "browse") void browse();
    if (button.dataset.ragAction === "export") void exportArchive();
    if (button.dataset.ragPlace === "downloads") { fileHandle = null; location = "downloads"; refresh(); }
    else if (button.dataset.ragPlace) void browse(button.dataset.ragPlace);
  });
  filename.addEventListener("input", () => { fileHandle = null; location = "downloads"; status.textContent = ""; completed = false; refresh(); });
  find("[data-rag-language]").addEventListener("change", (event) => {
    language = ragLanguage(event.target.value);
    rememberLanguage(language);
    status.textContent = "";
    refresh();
  });
  function onKeyDown(event) {
    event.stopPropagation();
    if (event.isComposing) return;
    if (event.key === "Escape") { event.preventDefault(); close(); }
    if (event.key === "Enter" && event.target === filename) { event.preventDefault(); void exportArchive(); }
    if (event.key === "Tab") {
      const controls = [...overlay.querySelectorAll("button:not(:disabled), input:not(:disabled), select:not(:disabled)")];
      const next = event.shiftKey ? controls.at(-1) : controls[0];
      if (document.activeElement === (event.shiftKey ? controls[0] : controls.at(-1))) { event.preventDefault(); next?.focus(); }
    }
  }
  document.body.append(overlay);
  document.addEventListener("keydown", onKeyDown, true);
  closeCurrent = close;
  refresh();
  filename.focus();
  filename.select();
}
