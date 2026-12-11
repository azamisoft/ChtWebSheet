// Browser integration plus optional local XLS/HTML samples. No customer files
// are checked in or sent to a service. Usage: node scripts/verify-rag-export.mjs [files...]
import assert from "node:assert/strict";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import path from "node:path";
import ExcelJS from "exceljs";
import XLSX from "@e965/xlsx";
import JSZip from "jszip";
import { chromium } from "@playwright/test";
import { createServer } from "vite";
import { createRagExport } from "../src/rag-export/export.js";
import { modelFromHtml, gridOf, DEFAULTS } from "../src/rag-export/units.js";

const artifacts = path.resolve("build/rag-export/verification");
await mkdir(artifacts, { recursive: true });
const workbook = new ExcelJS.Workbook(), sheet = workbook.addWorksheet("Strike regression");
sheet.getCell("A1").value = "Retained heading";
sheet.getCell("A2").value = "DELETED_ONLY_STRIKE";
sheet.getCell("A2").font = { strike: true };
sheet.getCell("A3").value = "DELETED_STRIKE_UNDERLINE";
sheet.getCell("A3").font = { strike: true, underline: "double", bold: true, italic: true };
sheet.getCell("A4").value = "RETAINED_UNDERLINE";
sheet.getCell("A4").font = { underline: true };
sheet.getCell("A5").value = { richText: [{ text: "DELETED_RICH", font: { strike: true } }, { text: "RETAINED_RICH", font: { italic: true } }] };
const fixture = path.join(artifacts, "strike.xlsx");
await workbook.xlsx.writeFile(fixture);

// Independent source check: BIFF8 LABELSST references XF -> FONT flags.
// The real design book's struck strings are LABELSST records (not drawing text).
function struckSourceCells(bytes) {
  const cfb = XLSX.CFB.read(bytes, { type: "buffer" });
  const data = Buffer.from((XLSX.CFB.find(cfb, "/Workbook") || XLSX.CFB.find(cfb, "/Book")).content);
  const fonts = [], xfs = [], cells = [];
  let sheetIndex = -1;
  for (let p = 0; p + 4 <= data.length;) {
    const id = data.readUInt16LE(p), length = data.readUInt16LE(p + 2), start = p + 4;
    if (start + length > data.length) break;
    if (id === 0x31) fonts.push(Boolean(data.readUInt16LE(start + 2) & 8));
    if (id === 0xe0) xfs.push(data.readUInt16LE(start));
    if (id === 0x809 && data.readUInt16LE(start + 2) === 0x10) sheetIndex++;
    if (id === 0xfd) {
      const fontId = xfs[data.readUInt16LE(start + 4)];
      if (fonts[fontId < 4 ? fontId : fontId - 1]) cells.push({ sheetIndex, row: data.readUInt16LE(start) + 1, col: data.readUInt16LE(start + 2) + 1 });
    }
    p = start + length;
  }
  return cells;
}

const server = await createServer({ root: process.cwd(), cacheDir: path.join(artifacts, "vite-cache"), server: { host: "127.0.0.1", port: 0 } });
let browser;
const report = { result: "PASS", languages: [], samples: [], artifacts };
try {
  await server.listen();
  browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || "chrome" });
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
  page.setDefaultTimeout(120000);
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.route("**/*", (route) => /^(127\.0\.0\.1|localhost)$/.test(new URL(route.request().url()).hostname) ? route.continue() : route.abort());
  await page.addInitScript(() => { window.__WEBSHEET_STANDALONE__ = true; });
  const origin = `http://127.0.0.1:${server.httpServer.address().port}`;
  await page.goto(origin);
  await page.waitForFunction(() => typeof window.__webSheetDevSheetModel === "function");
  const openDialog = async () => {
    await page.locator('[data-ribbon-command="rag-export"]').evaluate((button) => button.click());
    await page.locator("#ragExportDialog").waitFor();
  };
  const exportZip = async (file) => {
    const download = page.waitForEvent("download");
    await page.locator('[data-rag-action="export"]').click();
    await (await download).saveAs(file);
    await page.waitForFunction(() => document.querySelector("#ragExportDialog")?.getAttribute("aria-busy") === "false");
    return JSZip.loadAsync(await readFile(file));
  };
  await page.locator("#fileInput").setInputFiles(fixture);
  await page.waitForFunction(() => Boolean(window.__webSheetDevSheetModel("Strike regression")));
  // Export must include live edits without changing the editor's history/save target.
  await page.evaluate(() => window.__webSheetDevSetCell(8, 1, "UNSAVED_CURRENT_EDIT"));
  const before = await page.evaluate(() => ({ workbook: window.__webSheetDevWorkbookState(), history: window.__webSheetDevHistoryState() }));
  assert.equal(await page.locator('[data-ribbon-command="save-as"] + [data-ribbon-command="rag-export"]').count(), 1);
  await openDialog();
  for (const [language, title, button] of [["ja", "RAG データをエクスポート", "エクスポート"], ["zh", "导出 RAG 数据", "导出"], ["en", "Export RAG Data", "Export"]]) {
    await page.locator("[data-rag-language]").selectOption(language);
    assert.equal(await page.locator("#ragExportTitle").textContent(), title);
    assert.equal(await page.locator('[data-rag-action="export"]').textContent(), button);
    assert.equal(await page.locator("#ragExportDialog select").count(), 1, "language is the only selector: no file type");
    await page.screenshot({ path: path.join(artifacts, `dialog-${language}.png`) });
    const zip = await exportZip(path.join(artifacts, `strike-${language}.zip`));
    assert.deepEqual(Object.keys(zip.files), ["strike.units.jsonl", "strike.units.md"]);
    for (const entry of Object.values(zip.files)) {
      const text = await entry.async("string");
      assert.doesNotMatch(text, /DELETED_ONLY_STRIKE|DELETED_STRIKE_UNDERLINE|DELETED_RICH/);
      for (const live of ["RETAINED_UNDERLINE", "RETAINED_RICH", "UNSAVED_CURRENT_EDIT"]) assert.ok(text.includes(live));
    }
    report.languages.push(language);
  }
  assert.deepEqual(await page.evaluate(() => ({ workbook: window.__webSheetDevWorkbookState(), history: window.__webSheetDevHistoryState() })), before);
  await page.keyboard.press("Escape");
  assert.equal(await page.locator("#ragExportDialog").count(), 0);
  await openDialog();
  assert.equal(await page.locator("[data-rag-language]").inputValue(), "en", "language preference persists");
  // Native picker branch, permission errors and cancellation are tested without
  // touching the tester's real folders. Download branch above uses real ZIPs.
  await page.evaluate(() => {
    window.showSaveFilePicker = async (options) => {
      window.__ragPickerOptions = options;
      return { name: "chosen.zip", createWritable: async () => ({ write: async (blob) => { window.__ragSavedBytes = blob.size; }, close: async () => {} }) };
    };
  });
  await page.locator('[data-rag-action="browse"]').click();
  assert.equal(await page.locator("[data-rag-filename]").inputValue(), "chosen.zip");
  await page.locator('[data-rag-action="export"]').click();
  await page.waitForFunction(() => window.__ragSavedBytes > 0);
  assert.match(await page.locator(".rag-export-status").textContent(), /Exported chosen.zip/);
  await page.evaluate(() => { window.showSaveFilePicker = async () => { throw new DOMException("Cancelled", "AbortError"); }; });
  await page.locator('[data-rag-action="browse"]').click();
  assert.equal(await page.locator("[data-rag-filename]").inputValue(), "chosen.zip");
  await page.locator("[data-rag-filename]").fill("download-again");
  assert.match(await page.locator("#ragExportLocation").inputValue(), /Browser download/);
  await page.keyboard.press("Escape");

  let cancelledDownloads = 0;
  const cancelledDownload = () => cancelledDownloads++;
  page.on("download", cancelledDownload);
  await openDialog();
  await page.evaluate(() => {
    document.querySelector('[data-rag-action="export"]').click();
    document.querySelector('[data-rag-action="cancel"]').click();
  });
  await page.waitForTimeout(200);
  assert.equal(await page.locator("#ragExportDialog").count(), 0);
  assert.equal(cancelledDownloads, 0, "cancelled worker must not download later");
  page.off("download", cancelledDownload);

  for (const file of process.argv.slice(2)) {
    console.log(`Checking local sample: ${path.basename(file)}`);
    const source = await readFile(file);
    const names = /\.html?$/i.test(file) ? modelFromHtml(source.toString()).sheets.map((s) => s.name) : XLSX.read(source, { type: "buffer", bookSheets: true }).SheetNames;
    await page.locator("#fileInput").setInputFiles(path.resolve(file));
    if (report.samples.length === 0) await page.locator('[data-message-box-result="discard"]').click();
    await page.waitForFunction((name) => window.__webSheetDevWorkbookState().sourceName === name, path.basename(file));
    await page.waitForFunction((name) => Boolean(window.__webSheetDevSheetModel(name)), names.at(-1));
    const model = await page.evaluate((names) => ({ version: 8, sourceName: window.__webSheetDevWorkbookState().sourceName, sheets: names.map((name) => window.__webSheetDevSheetModel(name)) }), names);
    const index = report.samples.length;
    await writeFile(path.join(artifacts, `sample-${index}.json`), JSON.stringify(model));
    const expected = createRagExport(model, { language: "en" });
    let sourceStruckCells = 0;
    if (/\.xls$/i.test(file)) {
      const sourceCells = struckSourceCells(source);
      for (const cell of sourceCells) {
        const imported = model.sheets[cell.sheetIndex].cells[`${cell.row}:${cell.col}`];
        assert.match(imported?.css?.textDecoration || "", /line-through/, `source strike at ${cell.sheetIndex}:${cell.row}:${cell.col}`);
      }
      sourceStruckCells = sourceCells.length;
      if (sourceStruckCells) {
        assert.ok(expected.summary.struck > 0);
        const withDeleted = createRagExport(model, { includeStruck: true });
        assert.notEqual(expected.files[0].content, withDeleted.files[0].content);
      }
      // Verify the filtered grid omits every struck LABELSST anchor.
      const grids = model.sheets.map((s) => gridOf(s, DEFAULTS, { struck: 0, hidden: 0, dropped: 0, lineNumberColumns: [], revisionColumns: [] }));
      for (const c of sourceCells) assert.ok(!grids[c.sheetIndex].some((r) => r.row === c.row && r.cells.some((x) => x.col === c.col)));
    }
    await openDialog();
    const zip = await exportZip(path.join(artifacts, `sample-${index}.zip`));
    for (const entry of expected.files) {
      assert.equal(await zip.file(entry.name).async("string"), entry.content, "browser worker matches reusable core");
      await writeFile(path.join(artifacts, `sample-${index}.${entry.name.endsWith("jsonl") ? "jsonl" : "md"}`), entry.content);
    }
    report.samples.push({ file, sourceStruckCells, summary: expected.summary, sheets: expected.report.sheets.map(({ sheet, struck, diagrams, lines, looseLines, looseLineIds }) => ({ sheet, struck, diagrams, lines, looseLines, looseLineIds })) });
    assert.equal(expected.summary.cells, 0, "all nonfiltered cells covered");
    await page.keyboard.press("Escape");
  }
  assert.deepEqual(errors, []);
  await writeFile(path.join(artifacts, "report.json"), JSON.stringify(report, null, 2));
  console.log(JSON.stringify(report, null, 2));
} finally {
  await browser?.close();
  await server.close();
}
