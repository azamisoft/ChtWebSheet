// Exercise the production inline worker in a file:// standalone CWS, without
// replacing the user's installed runtime. Run npm run build:app first.
import assert from "node:assert/strict";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { execFileSync } from "node:child_process";
import { chromium } from "@playwright/test";
import JSZip from "jszip";
import { sequenceFixture, borderlessFixture } from "./fixtures/rag-recognition.mjs";

const artifacts = path.resolve("build/rag-export/standalone");
await mkdir(artifacts, { recursive: true });
const versionFile = path.resolve("public/download/version.json");
const previousVersion = await readFile(versionFile);
try {
  execFileSync(process.execPath, ["scripts/install-standalone-runtime.mjs"], { env: { ...process.env,
    WEBSHEET_RUNTIME_DIR: path.join(artifacts, "versioned"), WEBSHEET_RUNTIME_CURRENT_DIR: path.join(artifacts, "current") }, stdio: "pipe" });
} finally { await writeFile(versionFile, previousVersion); }
const model = { version: 8, sourceName: "offline.html", sheets: [{ name: "Offline", rowCount: 20, colCount: 10,
  rows: [], columns: [], merges: [], images: [], cells: {
    "1:1": { row: 1, col: 1, raw: "OFFLINE_CURRENT_CONTENT" },
    "2:1": { row: 2, col: 1, raw: "OFFLINE_DELETED_CONTENT", css: { textDecoration: "line-through" } },
  } }] };
model.sheets.push(...sequenceFixture({ headers: "mixed", lifelines: "mixed" }).sheets, ...borderlessFixture().sheets);
const file = path.join(artifacts, "offline.html");
await writeFile(file, `<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="current/websheet-standalone.css"></head><body><script id="websheet-model" type="application/json">${JSON.stringify(model)}</script><script src="current/websheet-standalone.js"></script></body></html>`);
const browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || "chrome" });
try {
  const page = await browser.newPage();
  page.setDefaultTimeout(30000);
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.route("**/*", (route) => route.request().url().startsWith("file:") ? route.continue() : route.abort());
  await page.goto(pathToFileURL(file).href);
  await page.locator(".sheet-tab").first().waitFor();
  await page.locator('[data-ribbon-command="rag-export"]').evaluate((button) => button.click());
  await page.locator("#ragExportDialog").waitFor();
  await page.locator("[data-rag-language]").selectOption("zh");
  const downloaded = page.waitForEvent("download");
  await page.locator('[data-rag-action="export"]').click();
  const zipFile = path.join(artifacts, "offline.rag.zip");
  await (await downloaded).saveAs(zipFile);
  const zip = await JSZip.loadAsync(await readFile(zipFile));
  assert.equal(Object.keys(zip.files).length, 2);
  for (const entry of Object.values(zip.files)) {
    const text = await entry.async("string");
    assert.match(text, /OFFLINE_CURRENT_CONTENT/);
    assert.doesNotMatch(text, /OFFLINE_DELETED_CONTENT/);
    assert.match(text, /sequenceDiagram/);
    assert.match(text, /USER_ID/);
  }
  await page.waitForFunction(() => document.querySelector("#ragExportDialog")?.getAttribute("aria-busy") === "false");
  await page.screenshot({ path: path.join(artifacts, "offline-export.png") });
  await page.keyboard.press("Escape");
  await page.evaluate(() => { window.showDirectoryPicker = undefined; });
  await page.locator('[data-ribbon-tab="tools"]').click();
  await page.locator('[data-ribbon-command="rag-batch-export"]').click();
  await page.locator("[data-batch-files]").setInputFiles(file);
  const batchDownloaded = page.waitForEvent("download");
  await page.locator('[data-batch-action="export"]').click();
  const batchFile = path.join(artifacts, "offline-batch.rag.zip");
  await (await batchDownloaded).saveAs(batchFile);
  const batchZip = await JSZip.loadAsync(await readFile(batchFile));
  assert.deepEqual(Object.keys(batchZip.files), Object.keys(zip.files));
  for (const name of Object.keys(zip.files)) assert.equal(await batchZip.file(name).async("string"), await zip.file(name).async("string"));
  await page.waitForFunction(() => document.querySelector("#ragBatchDialog")?.getAttribute("aria-busy") === "false");
  assert.equal(await page.locator('[data-batch-rows] tr[data-status="done"]').count(), 1);
  await page.screenshot({ path: path.join(artifacts, "offline-batch-export.png") });
  assert.deepEqual(errors, []);
  console.log(JSON.stringify({ result: "PASS", protocol: "file:", worker: "production inline", zipFile, batchFile }));
} finally { await browser.close(); }
