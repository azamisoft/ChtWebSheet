// Usage: node scripts/verify-legacy-xls-drawings.mjs /path/to/workbook.xls
// The supplied workbook stays local. No customer workbook is checked in.
import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import XLSX from "@e965/xlsx";
import { chromium } from "@playwright/test";
import { createServer } from "vite";
import { parseLegacyXlsDrawings } from "../src/legacy-xls-drawings.js";

const file = process.argv[2];
if (!file) throw new Error("Supply an XLS workbook containing supported OfficeArt shapes.");
const artifacts = await mkdtemp(path.join(os.tmpdir(), "cws-xls-drawings-"));
const cfb = XLSX.CFB.read(await readFile(file), { type: "buffer" });
const entry = XLSX.CFB.find(cfb, "/Workbook") || XLSX.CFB.find(cfb, "/Book");
const source = parseLegacyXlsDrawings(new Uint8Array(entry.content));
const names = source.sheets.map((sheet) => sheet.name);
assert.ok(source.sheets.some((sheet) => sheet.shapes.length), "fixture must contain drawings");
const server = await createServer({ root: process.cwd(), cacheDir: path.join(artifacts, "vite-cache"), server: { host: "127.0.0.1", port: 0 } });
let browser;
try {
  await server.listen();
  browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || "chrome" });
  const page = await browser.newPage({ viewport: { width: 1440, height: 1400 } });
  page.setDefaultTimeout(120000);
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.route("**/*", (route) => new URL(route.request().url()).hostname === "127.0.0.1" ? route.continue() : route.abort());
  // Exercise the regular CWS file picker in a standalone document, so HTML
  // reopening uses the local model loader without fetching a hosted runtime.
  await page.addInitScript(() => { window.__WEBSHEET_STANDALONE__ = true; });
  await page.goto(`http://127.0.0.1:${server.httpServer.address().port}`);
  await page.waitForFunction(() => typeof window.__webSheetDevSheetModel === "function");
  await page.locator("#fileInput").setInputFiles(path.resolve(file));
  await page.waitForFunction((name) => Boolean(window.__webSheetDevSheetModel(name)), names.at(-1));
  const snapshot = () => page.evaluate((names) => names.map((name) => {
    const sheet = window.__webSheetDevSheetModel(name);
    return { name, images: sheet.images, warnings: sheet.warnings };
  }), names);
  const imported = await snapshot();
  for (const [index, sheet] of imported.entries()) {
    const original = source.sheets[index];
    assert.equal(original.error, undefined);
    assert.equal(sheet.images.length, original.shapes.length, `${sheet.name}: all drawing objects imported`);
    assert.deepEqual(sheet.warnings, []);
    for (const shape of original.shapes) {
      const image = sheet.images.find((image) => image.id === `shape-xls-${shape.id}`);
      assert.ok(image?.shape, "editable shape");
      assert.equal(image.shape.text || "", shape.text?.value || "");
      assert.ok(image.ext.width > 0 && image.ext.height > 0, "visible geometry, including horizontal/vertical lines");
    }
    const ids = new Set(original.shapes.map((shape) => shape.id));
    for (const rule of original.connectors) {
      for (const side of ["start", "end"]) {
        if (!ids.has(rule[`${side}Id`]) || rule[`${side}Site`] === 0xffffffff) continue;
        const line = sheet.images.find((image) => image.id === `shape-xls-${rule.shapeId}`);
        assert.deepEqual(line.shape.connections?.[side], { imageId: `shape-xls-${rule[`${side}Id`]}`, site: `connection-${rule[`${side}Site`]}` });
      }
    }
    const anchor = original.shapes.find((shape) => shape.anchor)?.anchor;
    if (anchor) {
      await page.evaluate(({ name, row }) => { window.__webSheetDevSetActiveSheet(name); window.__webSheetDevCellClientRect(row, 1); }, { name: sheet.name, row: anchor.from.row + 57 });
      await page.screenshot({ path: path.join(artifacts, `sheet-${index}.png`) });
    }
  }
  await page.locator('[data-ribbon-command="save-as"]').evaluate((element) => element.click());
  await page.locator("[data-save-as-type]").selectOption("html");
  const downloadPromise = page.waitForEvent("download");
  await page.locator('[data-data-dialog-action="save-as-ok"]').click();
  const saved = path.join(artifacts, "drawing-roundtrip.html");
  await (await downloadPromise).saveAs(saved);
  await page.locator("#fileInput").setInputFiles(saved);
  await page.waitForFunction(() => window.__webSheetDevWorkbookState().sourceName === "drawing-roundtrip.html");
  const reopened = await snapshot();
  const drawings = (sheets) => sheets.map((sheet) => sheet.images.map(({ id, shape, tl, br, ext }) => ({ id, shape, tl, br, ext })));
  assert.deepEqual(drawings(reopened), drawings(imported), "CWS save/reopen retains text, style, anchors and connections");
  assert.deepEqual(errors, []);
  const report = { result: "PASS", sheets: imported.map((sheet) => ({ name: sheet.name, shapes: sheet.images.length, texts: sheet.images.filter((image) => image.shape.text).length, attachedEndpoints: sheet.images.reduce((count, image) => count + Object.keys(image.shape.connections || {}).length, 0) })), artifacts };
  await writeFile(path.join(artifacts, "report.json"), JSON.stringify(report, null, 2));
  console.log(JSON.stringify(report, null, 2));
} finally {
  await browser?.close();
  await server.close();
}
