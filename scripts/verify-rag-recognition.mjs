// Offline cross-repository check: validated Agent PHP -> actual JS normalizer ->
// CWS operations/preview -> HTML save/reopen -> RAG. No inference service calls.
// Usage: node scripts/verify-rag-recognition.mjs /path/to/cws-agent
import assert from "node:assert/strict";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { chromium } from "@playwright/test";
import { createServer } from "vite";
import { createRagExport } from "../src/rag-export/export.js";
import { modelFromHtml } from "../src/rag-export/units.js";
import { sequenceFixture } from "./fixtures/rag-recognition.mjs";

const agentRoot = path.resolve(process.argv[2] || "../cws-agent");
const artifacts = path.resolve("build/rag-export/recognition");
await mkdir(artifacts, { recursive: true });
const opsFile = path.join(artifacts, "agent-ops.json");
execFileSync("php", [path.join(agentRoot, "test/document-semantics.test.php"), opsFile]);
const sourceOps = JSON.parse(await readFile(opsFile, "utf8"));
const sequenceTag = { version: 1, kind: "sequence", regionId: "cell-roles" };
const tableTag = { version: 1, kind: "table", regionId: "native-table", hasHeaders: true };
const roleOps = [
  { type: "setCell", sheetName: "Cell roles", cell: "C2", value: "Participant", semantic: { ...sequenceTag, role: "participant", key: "p0" } },
  { type: "setBorders", sheetName: "Cell roles", range: "C3:C10", preset: "right", semantic: { ...sequenceTag, role: "lifeline", participant: "p0" } },
  { type: "setRange", sheetName: "Native", range: "A1:B1", values: [["Name", "Value"]], semantic: { ...tableTag, role: "header" } },
  { type: "setRange", sheetName: "Native", range: "A2:B3", values: [["Item A", 1], ["Item B", 2]], semantic: { ...tableTag, role: "data" } },
  { type: "createTable", sheetName: "Native", range: "A1:B3", name: "Records", hasHeaders: true, semantic: { ...tableTag, role: "table" } },
];
const ops = JSON.parse(execFileSync(process.execPath, [path.join(agentRoot, "test/helpers/normalize-document-ops.mjs")], { input: JSON.stringify([...sourceOps.sequence, ...sourceOps.table, ...roleOps]), encoding: "utf8" }));
assert.equal(ops.filter((o) => o.semantic).length, 14);

const server = await createServer({ root: process.cwd(), cacheDir: path.join(artifacts, "vite-cache"), server: { host: "127.0.0.1", port: 0 } });
let browser;
try {
  await server.listen();
  browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || "chrome" });
  const page = await browser.newPage({ viewport: { width: 1400, height: 950 } });
  page.setDefaultTimeout(60000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.route("**/*", (route) => new URL(route.request().url()).hostname === "127.0.0.1" ? route.continue() : route.abort());
  await page.addInitScript(() => { window.__WEBSHEET_STANDALONE__ = true; });
  await page.goto(`http://127.0.0.1:${server.httpServer.address().port}`);
  await page.waitForFunction(() => !!window.__webSheetDevLoadBlob);
  let loadIndex = 0;
  const loadModel = async (model) => {
    const name = `semantics-${++loadIndex}.html`;
    const html = `<!doctype html><html><body><script id="websheet-model" type="application/json">${JSON.stringify(model).replace(/</g,"\\u003c")}</script></body></html>`;
    await page.locator("#fileInput").setInputFiles({ name, mimeType: "text/html", buffer: Buffer.from(html) });
    await page.waitForFunction((name) => window.ChtWebSheetAgentRuntime.state.model?.sourceName === name, name);
  };
  const snapshot = () => page.evaluate(() => structuredClone(window.ChtWebSheetAgentRuntime.state.model));
  const saveReopen = async (name) => {
    await page.locator('[data-ribbon-command="save-as"]').evaluate((b) => b.click());
    await page.locator("[data-save-as-type]").selectOption("html");
    const download = page.waitForEvent("download");
    await page.locator('[data-data-dialog-action="save-as-ok"]').click();
    const file = path.join(artifacts, `${name}.html`);
    await (await download).saveAs(file);
    const html = await readFile(file, "utf8");
    const stored = modelFromHtml(html);
    await page.locator("#fileInput").setInputFiles(file);
    await page.waitForFunction((name) => window.ChtWebSheetAgentRuntime.state.model?.sourceName === name, path.basename(file));
    return { stored, reopened: await snapshot() };
  };
  const emptySheet = (name) => ({ name, rowCount: 40, colCount: 20, cells: {}, images: [], merges: [], rows: [], columns: [], defaultColumnWidth: 64, defaultRowHeight: 20 });
  await loadModel({ version: 8, sourceName: "semantics.html", sheets: ["Sequence", "Fields", "Cell roles", "Native"].map(emptySheet) });
  const preview = await page.evaluate((ops) => window.ChtWebSheetAgentRuntime.operations.previewOps(ops), ops);
  const visible = await snapshot();
  assert.equal(visible.sheets[0].images.filter((i) => i.semantic).length, 8);
  assert.equal(visible.sheets[1].cells["2:2"].semantic.role, "table");
  assert.equal(visible.sheets[2].cells["3:3"].semantic.role, "lifeline", "empty bordered cell retains its role");
  assert.equal(visible.sheets[3].tables[0].semantic.role, "table");
  await page.evaluate((id) => window.ChtWebSheetAgentRuntime.operations.setPreviewVisible(id, false), preview.previewId);
  assert.equal((await snapshot()).sheets[0].images.length, 0, "preview rollback removes metadata with drawings");
  assert.equal((await snapshot()).sheets[1].cells["2:2"], undefined, "preview rollback removes cell marker");
  assert.equal((await snapshot()).sheets[2].cells["3:3"], undefined, "preview rollback removes border-only marker");
  await page.evaluate((id) => window.ChtWebSheetAgentRuntime.operations.commitPreview(id), preview.previewId);
  const committed = await snapshot();
  const exported = createRagExport(committed);
  await writeFile(path.join(artifacts, "agent-before.json"), JSON.stringify(committed));
  assert.equal(exported.report.sheets[0].sequences, 1, JSON.stringify(exported.report.sheets[0].recognition));
  assert.ok(exported.report.sheets[1].recognition.some((r) => r.evidence === "declared-table"));
  assert.equal(exported.summary.cells, 0);
  const { stored, reopened } = await saveReopen("agent-semantics");
  const markers = (model) => model.sheets.map((s) => ({ images: s.images.map((i) => i.semantic), tables: (s.tables || []).map((t) => t.semantic), cells: Object.entries(s.cells).filter(([,c]) => c.semantic).map(([key,c]) => [key,c.semantic]).sort(([a],[b]) => a.localeCompare(b)) }));
  assert.deepEqual(markers(stored), markers(committed), "HTML preserves semantic markers");
  assert.deepEqual(markers(reopened), markers(committed), "reopen preserves semantic markers");
  const after = createRagExport(reopened);
  assert.equal(after.report.sheets[0].sequences, 1);
  await writeFile(path.join(artifacts, "agent.jsonl"), after.files[0].content);
  await page.evaluate(() => window.__webSheetDevSetActiveSheet("Sequence"));
  await page.screenshot({ path: path.join(artifacts, "agent-sequence.png") });

  // Real CWS serialization may compact border-only cells into style ranges.
  const combinations = [];
  for (const headers of ["cells", "shapes"]) for (const lifelines of ["cells", "shapes"]) {
    await loadModel(sequenceFixture({ headers, lifelines, sharedBorders: true }));
    const { reopened } = await saveReopen(`${headers}-${lifelines}`);
    const result = createRagExport(reopened);
    assert.equal(result.report.sheets[0].sequences, 1, `${headers}/${lifelines}: ${JSON.stringify(result.report.sheets[0].recognition)}`);
    assert.equal(result.summary.cells, 0);
    await writeFile(path.join(artifacts, `${headers}-${lifelines}.jsonl`), result.files[0].content);
    combinations.push({ headers, lifelines, result: "PASS" });
  }
  assert.deepEqual(errors, []);
  const report = { result: "PASS", agentNormalization: true, previewRollback: true, semanticSaveReopen: true, combinations, artifacts };
  await writeFile(path.join(artifacts, "report.json"), JSON.stringify(report, null, 2));
  console.log(JSON.stringify(report, null, 2));
} finally { await browser?.close(); await server.close(); }
