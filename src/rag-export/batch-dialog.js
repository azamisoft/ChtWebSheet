import { RAG_LANGUAGES, ragLanguage, ragMessage } from "./messages.js";
import { closeRagExportDialog, initRagExportMenu, preferredLanguage } from "./dialog.js";
import { exportRagInWorker } from "./client.js";
import { RAG_FILE_ACCEPT, sourcesFromFiles, sourcesFromDirectory, directoryDestination, nextRagZipName, runRagBatch } from "./batch.js";
import "./batch-dialog.css";

let activeDialog;
const escape = (v) => String(v).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

export function openRagBatchDialog({ readModel, saveBlob, beforeOpen }) {
  if (activeDialog) { activeDialog.focus(); return; }
  closeRagExportDialog();
  beforeOpen?.();
  const previousFocus = document.activeElement;
  const canChooseDirectory = typeof window.showDirectoryPicker === "function";
  let language = preferredLanguage(), sources = [], sourceDirectory = null, sourceFiles = null, outputDirectory = null;
  let busy = false, scanning = false, closed = false, controller = null, scanController = null, results = [], outcome = null;
  const overlay = document.createElement("div");
  overlay.id = "ragBatchDialog"; overlay.className = "excel-dialog-overlay";
  overlay.dataset.cwsNoTranslate = "";
  overlay.innerHTML = `<div class="excel-mini-dialog rag-batch-dialog" role="dialog" aria-modal="true" aria-labelledby="ragBatchTitle" data-dialog-chrome-enhanced="true">
    <div class="excel-mini-titlebar"><span id="ragBatchTitle" data-rag-batch-label="batchMenu"></span><button type="button" class="dialog-chrome-close" data-batch-action="close">×</button></div>
    <div class="excel-mini-body rag-batch-body">
      <div class="rag-batch-toolbar"><button type="button" class="excel-mini-button" data-batch-action="files" data-rag-batch-label="selectFiles"></button><button type="button" class="excel-mini-button" data-batch-action="folder" data-rag-batch-label="selectFolder"></button><button type="button" class="excel-mini-button" data-batch-action="clear" data-rag-batch-label="clearFiles"></button>
      <label class="rag-batch-language"><span data-rag-batch-label="language"></span><select data-batch-language>${Object.entries(RAG_LANGUAGES).map(([id,name]) => `<option value="${id}">${name}</option>`).join("")}</select></label></div>
      <div class="rag-batch-options"><label><input type="checkbox" data-batch-recursive checked> <span data-rag-batch-label="recursive"></span></label><span data-batch-count></span></div>
      <p class="rag-batch-note" data-rag-batch-label="batchDescription"></p>
      <div class="rag-batch-list"><table><thead><tr><th data-rag-batch-label="sourceFiles"></th><th data-rag-batch-label="fileStatus"></th><th data-rag-batch-label="outputFile"></th></tr></thead><tbody data-batch-rows></tbody></table><p data-batch-empty></p></div>
      <div class="rag-batch-destination"><label for="ragBatchDestination" data-rag-batch-label="outputFolder"></label><input id="ragBatchDestination" readonly><button type="button" class="excel-mini-button" data-batch-action="output" data-rag-batch-label="chooseOutput"></button></div>
      <p class="rag-batch-note" data-rag-batch-label="batchSourceNote"></p>
      ${canChooseDirectory ? "" : '<p class="rag-batch-note" data-rag-batch-label="folderFallback"></p>'}
      <progress data-batch-progress value="0" max="1"></progress><div class="rag-batch-status" role="status" aria-live="polite"></div>
    </div><div class="excel-mini-actions"><button type="button" class="excel-mini-button is-primary" data-batch-action="export" data-rag-batch-label="export"></button><button type="button" class="excel-mini-button" data-batch-action="close" data-batch-close></button></div>
    <input type="file" accept="${RAG_FILE_ACCEPT}" multiple hidden data-batch-files>
    <input type="file" webkitdirectory multiple hidden data-batch-folder>
  </div>`;
  const find = (s) => overlay.querySelector(s), all = (s) => [...overlay.querySelectorAll(s)];
  const status = find(".rag-batch-status"), rows = find("[data-batch-rows]"), progress = find("[data-batch-progress]");
  const t = (key, values) => ragMessage(language, key, values);
  function summaryText() { return outcome ? `${t(outcome.stopped ? "batchStopped" : "batchComplete", outcome)}${outcome.fatalError ? `\n${outcome.fatalError}` : ""}` : ""; }
  function updateRow(index, result) {
    results[index] = result;
    const row = rows.children[index];
    if (!row) return;
    row.dataset.status = result.status;
    row.cells[1].textContent = t(({ review: "batchReview", failed: "batchFailed" })[result.status] || result.status);
    row.cells[2].textContent = result.error || result.output || "";
    row.cells[2].title = result.summary ? t("summary", result.summary) + "\n" + t("review", result.summary) : result.error || result.output || "";
    progress.value = results.filter((r) => ["done", "review", "failed", "notProcessed"].includes(r.status)).length;
  }
  function refresh() {
    overlay.lang = language === "zh" ? "zh-CN" : language;
    all("[data-rag-batch-label]").forEach((e) => { e.textContent = t(e.dataset.ragBatchLabel); });
    find("[data-batch-language]").value = language;
    find("#ragBatchDestination").value = outputDirectory?.name || t(canChooseDirectory ? "noOutput" : "browserDestination");
    find("[data-batch-count]").textContent = t("fileCount", { count: sources.length });
    find("[data-batch-empty]").textContent = t(sourceDirectory || sourceFiles ? "noSupportedFiles" : "noFiles");
    find("[data-batch-empty]").hidden = sources.length > 0;
    find("[data-batch-close]").textContent = t(busy ? "stop" : "close");
    all('[data-batch-action="close"]').forEach((b) => b.setAttribute("aria-label", t(busy ? "stop" : "close")));
    all("button, input, select").forEach((e) => { if (e.dataset.batchAction !== "close") e.disabled = busy || scanning; });
    find('[data-batch-action="export"]').disabled = busy || scanning || !sources.length || (canChooseDirectory && !outputDirectory);
    find('[data-batch-action="output"]').disabled = busy || scanning || !canChooseDirectory;
    find("[data-batch-recursive]").disabled = busy || scanning || (!sourceDirectory && !sourceFiles?.some((f) => f.webkitRelativePath));
    overlay.setAttribute("aria-busy", String(busy || scanning));
    progress.setAttribute("aria-label", t("batchMenu"));
    results.forEach((result, index) => updateRow(index, result));
    initRagExportMenu(language);
  }
  function setSources(next) {
    sources = next; outcome = null;
    results = sources.map((s) => ({ source: s.path, status: "queued" }));
    rows.innerHTML = sources.map((s) => `<tr><td title="${escape(s.path)}">${escape(s.path)}</td><td></td><td></td></tr>`).join("");
    progress.max = Math.max(1, sources.length); progress.value = 0;
    status.textContent = ""; refresh();
  }
  async function scan() {
    scanning = true; scanController = new AbortController(); status.textContent = t("scanning"); refresh();
    try {
      const recursive = find("[data-batch-recursive]").checked;
      const next = sourceDirectory ? await sourcesFromDirectory(sourceDirectory, { recursive, signal: scanController.signal }) : sourcesFromFiles(sourceFiles || [], { recursive });
      if (!closed) setSources(next);
    } catch (e) { if (!closed && e.name !== "AbortError") { setSources([]); status.textContent = t("scanFailed", { error: e.message }); } }
    finally { scanning = false; scanController = null; if (!closed) refresh(); }
  }
  function close() {
    if (busy) { controller?.abort(); status.textContent = t("stopping"); return; }
    closed = true; scanController?.abort(); overlay.remove();
    document.removeEventListener("keydown", onKey, true);
    activeDialog = null;
    if (previousFocus?.isConnected) previousFocus.focus({ preventScroll: true });
  }
  async function chooseFolder(output) {
    if (!canChooseDirectory) { if (!output) find("[data-batch-folder]").click(); return; }
    try {
      const directory = await window.showDirectoryPicker({ id: output ? "cws-rag-output" : "cws-rag-input", mode: output ? "readwrite" : "read" });
      if (closed) return;
      if (output) { outputDirectory = directory; refresh(); }
      else { sourceDirectory = directory; sourceFiles = null; await scan(); }
    } catch (e) { if (!closed && e.name !== "AbortError") status.textContent = t(output ? "pickerError" : "scanFailed", { error: e.message }); }
  }
  async function start() {
    if (busy || scanning || !sources.length || (canChooseDirectory && !outputDirectory)) return;
    busy = true; outcome = null; controller = new AbortController();
    results = sources.map((s) => ({ source: s.path, status: "queued" })); status.textContent = ""; refresh();
    try {
      if (outputDirectory?.queryPermission && await outputDirectory.queryPermission({ mode: "readwrite" }) !== "granted") {
        if (await outputDirectory.requestPermission({ mode: "readwrite" }) !== "granted") throw new DOMException(t("noOutput"), "NotAllowedError");
      }
      const reserved = new Set();
      const destination = outputDirectory ? await directoryDestination(outputDirectory, controller.signal) : {
        allocateName: (name) => nextRagZipName(name, reserved), write: (name, buffer) => saveBlob(new Blob([buffer], { type: "application/zip" }), name),
      };
      outcome = await runRagBatch(sources, { readModel, destination, language, signal: controller.signal, createArchive: exportRagInWorker,
        onUpdate: (index, result) => { updateRow(index, result); if (!controller.signal.aborted) status.textContent = t("batchProgress", { current: index + 1, total: sources.length, name: result.source }); } });
      status.textContent = summaryText();
    } catch (e) {
      results.forEach((result, index) => updateRow(index, { ...result, status: "notProcessed" }));
      outcome = { stopped: true, exported: 0, failed: 0, remaining: sources.length, fatalError: e.name === "AbortError" ? null : e.message };
      status.textContent = summaryText();
    }
    finally { busy = false; controller = null; refresh(); }
  }
  overlay.addEventListener("click", (event) => {
    const action = event.target.closest("button")?.dataset.batchAction;
    if (action === "close") close();
    if (action === "files") find("[data-batch-files]").click();
    if (action === "folder") void chooseFolder(false);
    if (action === "output") void chooseFolder(true);
    if (action === "export") void start();
    if (action === "clear") { sourceDirectory = null; sourceFiles = null; setSources([]); }
  });
  for (const selector of ["[data-batch-files]", "[data-batch-folder]"]) find(selector).addEventListener("change", (event) => {
    if (!event.target.files.length) return;
    sourceFiles = [...event.target.files]; sourceDirectory = null; event.target.value = ""; void scan();
  });
  find("[data-batch-recursive]").addEventListener("change", () => void scan());
  find("[data-batch-language]").addEventListener("change", (event) => {
    language = ragLanguage(event.target.value);
    try { localStorage.setItem("cws.ragExport.language", language); } catch { /* Optional preference. */ }
    refresh(); status.textContent = summaryText();
  });
  function onKey(event) {
    event.stopPropagation();
    if (event.isComposing) return;
    if (event.key === "Escape") { event.preventDefault(); close(); }
    if (event.key === "Tab") {
      const controls = all("button:not(:disabled), input:not(:disabled):not([hidden]), select:not(:disabled)");
      if (document.activeElement === (event.shiftKey ? controls[0] : controls.at(-1))) { event.preventDefault(); (event.shiftKey ? controls.at(-1) : controls[0])?.focus(); }
    }
  }
  document.body.append(overlay); document.addEventListener("keydown", onKey, true);
  activeDialog = { focus: () => find('[data-batch-action="files"]').focus() };
  setSources([]); activeDialog.focus();
}
