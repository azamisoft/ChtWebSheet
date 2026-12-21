// Real UI, importer, worker and ZIP writes. OS pickers return isolated OPFS
// directories; no user folder is changed. Optional local files stay in build/.
// Usage: node scripts/verify-rag-batch.mjs [/path/to/design.xls ...]
import assert from "node:assert/strict";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import path from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { chromium } from "@playwright/test";
import { createServer } from "vite";
import { sequenceFixture, borderlessFixture } from "./fixtures/rag-recognition.mjs";

const artifacts = path.resolve("build/rag-export/batch-verification");
await mkdir(artifacts, { recursive: true });
const book = new ExcelJS.Workbook(), sheet = book.addWorksheet("Saved workbook");
sheet.getCell("A1").value = "SAVED_XLSX_CONTENT";
sheet.getCell("A2").value = "DELETED_XLSX_CONTENT"; sheet.getCell("A2").font = { strike: true };
sheet.getCell("A3").value = { formula: "20+22", result: 42 };
const xlsx = path.join(artifacts, "report.xlsx"), xlsm = path.join(artifacts, "macro.xlsm");
await book.xlsx.writeFile(xlsx); await writeFile(xlsm, await readFile(xlsx));
const model = { version: 8, sourceName: "report.html", sheets: [
  { name: "Saved HTML", rowCount: 10, colCount: 6, rows: [], columns: [], merges: [], images: [], cells: {
    "1:1": { row: 1, col: 1, raw: "SAVED_HTML_CONTENT" },
    "2:1": { row: 2, col: 1, raw: "DELETED_HTML_CONTENT", css: { textDecoration: "line-through" } },
  } }, ...sequenceFixture({ headers: "mixed", lifelines: "mixed" }).sheets, ...borderlessFixture().sheets,
] };
const html = `<html><script id="websheet-model" type="application/json">${JSON.stringify(model)}</script><script>window.__sourceScriptExecuted=true</script></html>`;
const htmlFile = path.join(artifacts, "report.html"), broken = path.join(artifacts, "broken.html");
await writeFile(htmlFile, html); await writeFile(broken, "<html>No CWS data</html>");
const extraFiles = process.argv.slice(2).map((file) => path.resolve(file));
const inputs = [htmlFile, xlsx, xlsm, broken, ...extraFiles];
const server = await createServer({ root: process.cwd(), cacheDir: path.join(artifacts, "vite-cache"), server: { host: "127.0.0.1", port: 0 } });
let browser;
const report = { result: "PASS", languages: [], outputs: [], artifacts };
try {
  await server.listen();
  browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || "chrome" });
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
  page.setDefaultTimeout(120000);
  const errors = []; page.on("pageerror", (error) => errors.push(error.message));
  await page.route("**/*", (route) => /^(127\.0\.0\.1|localhost)$/.test(new URL(route.request().url()).hostname) ? route.continue() : route.abort());
  await page.addInitScript(() => { window.__WEBSHEET_STANDALONE__ = true; });
  await page.goto(`http://127.0.0.1:${server.httpServer.address().port}`);
  await page.waitForFunction(() => typeof window.__webSheetDevSheetModel === "function");
  const snapshot = () => page.evaluate(() => ({ workbook: window.__webSheetDevWorkbookState(), history: window.__webSheetDevHistoryState(), model: window.ChtWebSheetAgentRuntime.state.model }));
  const openDialog = async () => {
    await page.locator('[data-ribbon-tab="tools"]').click();
    await page.locator('[data-ribbon-command="rag-batch-export"]').click();
    await page.locator("#ragBatchDialog").waitFor();
  };
  const waitIdle = () => page.waitForFunction(() => document.querySelector("#ragBatchDialog")?.getAttribute("aria-busy") === "false");
  const rows = () => page.locator("[data-batch-rows] tr").evaluateAll((rows) => rows.map((r) => ({ source: r.cells[0].textContent, status: r.dataset.status, output: r.cells[2].textContent, details: r.cells[2].title })));
  const readOutputs = () => page.evaluate(async () => {
    const result = [];
    for await (const [name, handle] of window.__batchDestination.entries()) if (handle.kind === "file") {
      result.push({ name, bytes: Array.from(new Uint8Array(await (await handle.getFile()).arrayBuffer())) });
    }
    return result;
  });
  assert.equal(await page.locator('[data-ribbon-tab="tools"] + [data-ribbon-tab="help"]').count(), 1);
  // The tool is available before a workbook has been opened.
  await openDialog(); await page.keyboard.press("Escape");
  await page.locator("#fileInput").setInputFiles(xlsx);
  await page.waitForFunction(() => Boolean(window.__webSheetDevSheetModel("Saved workbook")));
  await page.evaluate(() => window.__webSheetDevSetCell(8, 1, "UNSAVED_EDITOR_ONLY"));
  const before = await snapshot();
  await page.evaluate(async (html) => {
    const root = await navigator.storage.getDirectory();
    const directory = await root.getDirectoryHandle("cws-batch-test", { create: true });
    const put = async (dir, name, content) => {
      const file = await dir.getFileHandle(name, { create: true }); const writer = await file.createWritable();
      await writer.write(content); await writer.close();
    };
    window.__batchDestination = await directory.getDirectoryHandle("output", { create: true });
    window.__batchSource = await directory.getDirectoryHandle("input", { create: true });
    await put(window.__batchDestination, "report.rag.zip", "KEEP_EXISTING_ZIP");
    await put(window.__batchSource, "folder.htm", html);
    await put(window.__batchSource, "ignore.txt", "Ignored");
    await put(window.__batchSource, "~$locked.xlsx", "Ignored");
    const nested = await window.__batchSource.getDirectoryHandle("nested", { create: true });
    await put(nested, "folder.html", html);
    window.__batchPickerOptions = [];
    window.showDirectoryPicker = async (options) => {
      window.__batchPickerOptions.push(options);
      return options.id === "cws-rag-output" ? window.__batchDestination : window.__batchSource;
    };
  }, html);
  await openDialog();
  assert.equal(await page.locator('[data-batch-action="export"]').isDisabled(), true);
  await page.locator("[data-batch-files]").setInputFiles(inputs); await waitIdle();
  assert.equal((await rows()).length, inputs.length);
  assert.ok((await rows()).every((r) => r.status === "queued"));
  assert.equal(await page.locator('[data-batch-action="export"]').isDisabled(), true);
  await page.locator('[data-batch-action="output"]').click();
  assert.equal(await page.locator("#ragBatchDestination").inputValue(), "output");
  for (const [language, title, button] of [["ja", "RAG データを一括エクスポート", "エクスポート"], ["zh", "批量导出RAG数据", "导出"], ["en", "Batch Export RAG Data", "Export"]]) {
    await page.locator("[data-batch-language]").selectOption(language);
    assert.equal(await page.locator("#ragBatchTitle").textContent(), title);
    assert.equal(await page.locator('[data-batch-action="export"]').textContent(), button);
    assert.equal(await page.locator("#ragBatchDialog select").count(), 1);
    await page.screenshot({ path: path.join(artifacts, `dialog-${language}.png`) });
    report.languages.push(language);
  }
  await page.locator('[data-batch-action="export"]').click(); await waitIdle();
  const firstRows = await rows(); report.outputs = firstRows;
  assert.equal(firstRows.filter((r) => r.status === "failed").length, 1);
  assert.equal(firstRows.filter((r) => ["done", "review"].includes(r.status)).length, inputs.length - 1);
  const outputs = await readOutputs();
  assert.equal(outputs.length, inputs.length, "one ZIP per valid file plus the unchanged preexisting file");
  assert.equal(Buffer.from(outputs.find((f) => f.name === "report.rag.zip").bytes).toString(), "KEEP_EXISTING_ZIP");
  assert.ok(outputs.some((f) => f.name === "report (2).rag.zip"));
  assert.ok(outputs.some((f) => f.name === "report (3).rag.zip"));
  for (const output of outputs.filter((f) => f.name !== "report.rag.zip")) {
    const zip = await JSZip.loadAsync(Buffer.from(output.bytes));
    const entries = Object.keys(zip.files); assert.equal(entries.length, 2);
    assert.ok(entries.some((n) => n.endsWith(".units.jsonl"))); assert.ok(entries.some((n) => n.endsWith(".units.md")));
    const text = await zip.file(entries.find((n) => n.endsWith(".units.md"))).async("string");
    assert.doesNotMatch(text, /DELETED_(HTML|XLSX)_CONTENT|UNSAVED_EDITOR_ONLY/);
    const row = firstRows.find((r) => r.output === output.name);
    if (row.source === "report.html") { assert.match(text, /SAVED_HTML_CONTENT/); assert.match(text, /sequenceDiagram/); assert.match(text, /USER_ID/); }
    if (/^(report\.xlsx|macro\.xlsm)$/.test(row.source)) { assert.match(text, /SAVED_XLSX_CONTENT/); assert.match(text, /42/); }
    await writeFile(path.join(artifacts, output.name), Buffer.from(output.bytes));
  }
  assert.equal(await page.evaluate(() => !!window.__sourceScriptExecuted), false, "source HTML scripts never execute");
  assert.deepEqual(await snapshot(), before, "batch import does not change the editor's model, save target or history");
  await page.screenshot({ path: path.join(artifacts, "completed.png") });

  // Real directory iteration, recursive toggle, repeated output names and Stop.
  await page.locator('[data-batch-action="folder"]').click(); await waitIdle();
  assert.equal((await rows()).length, 2);
  await page.locator("[data-batch-recursive]").uncheck(); await waitIdle(); assert.equal((await rows()).length, 1);
  await page.locator("[data-batch-recursive]").check(); await waitIdle(); assert.equal((await rows()).length, 2);
  await page.evaluate(() => { document.querySelector('[data-batch-action="export"]').click(); document.querySelector("[data-batch-close]").click(); });
  await waitIdle(); assert.ok((await rows()).every((r) => r.status === "notProcessed"));
  assert.equal((await readOutputs()).length, outputs.length);
  await page.locator('[data-batch-action="export"]').click(); await waitIdle();
  assert.ok((await rows()).every((r) => ["done", "review"].includes(r.status)));
  const afterFolder = await readOutputs();
  assert.ok(afterFolder.some((f) => f.name === "folder.rag.zip"));
  assert.ok(afterFolder.some((f) => f.name === "folder (2).rag.zip"));
  assert.deepEqual(await page.evaluate(() => window.__batchPickerOptions), [{ id: "cws-rag-output", mode: "readwrite" }, { id: "cws-rag-input", mode: "read" }]);
  await page.keyboard.press("Escape");

  // Browsers without File System Access use a folder input and separate downloads.
  await page.evaluate(() => { window.showDirectoryPicker = undefined; });
  await openDialog();
  const fallbackFolder = path.join(artifacts, "fallback-source");
  await mkdir(path.join(fallbackFolder, "nested"), { recursive: true });
  await writeFile(path.join(fallbackFolder, "a.html"), html);
  await writeFile(path.join(fallbackFolder, "nested", "b.html"), html);
  await page.locator("[data-batch-folder]").setInputFiles(fallbackFolder); await waitIdle();
  assert.equal((await rows()).length, 2);
  const downloads = []; page.on("download", (download) => downloads.push(download));
  await page.locator('[data-batch-action="export"]').click(); await waitIdle();
  await page.waitForFunction(() => document.querySelector(".rag-batch-status").textContent.includes("2 exported"));
  assert.equal(downloads.length, 2);
  for (const download of downloads) {
    const file = path.join(artifacts, `fallback-${download.suggestedFilename()}`); await download.saveAs(file);
    assert.equal(Object.keys((await JSZip.loadAsync(await readFile(file))).files).length, 2);
  }
  assert.deepEqual(await snapshot(), before);
  assert.deepEqual(errors, []);
  await writeFile(path.join(artifacts, "report.json"), JSON.stringify(report, null, 2));
  console.log(JSON.stringify(report, null, 2));
} finally { await browser?.close(); await server.close(); }
