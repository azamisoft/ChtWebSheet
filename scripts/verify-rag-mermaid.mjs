// Validate and render exported graphs locally using an independently installed
// Mermaid dist. Usage: node scripts/verify-rag-mermaid.mjs /path/to/mermaid/dist files.units.jsonl...
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { createServer } from "node:http";
import path from "node:path";
import { chromium } from "@playwright/test";

const [distArg, ...files] = process.argv.slice(2);
if (!distArg || !files.length) throw new Error("Supply Mermaid's dist directory and at least one JSONL export.");
const dist = path.resolve(distArg);
const server = createServer(async (req, res) => {
  if (req.url === "/") { res.setHeader("Content-Type", "text/html"); res.end("<!doctype html><html><body></body></html>"); return; }
  const target = path.resolve(dist, `.${decodeURIComponent(new URL(req.url, "http://localhost").pathname)}`);
  if (!target.startsWith(dist + path.sep)) { res.statusCode = 404; res.end(); return; }
  try { const content = await readFile(target); res.setHeader("Content-Type", "text/javascript"); res.end(content); }
  catch { res.statusCode = 404; res.end(); }
});
await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
let browser;
try {
  browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || "chrome" });
  const page = await browser.newPage();
  await page.route("**/*", (route) => new URL(route.request().url()).hostname === "127.0.0.1" ? route.continue() : route.abort());
  await page.goto(`http://127.0.0.1:${server.address().port}`);
  await page.evaluate(async () => {
    const { default: mermaid } = await import("/mermaid.esm.min.mjs");
    mermaid.initialize({ startOnLoad: false, securityLevel: "strict" });
    window.validator = mermaid;
  });
  for (const file of files) {
    const units = (await readFile(file, "utf8")).trim().split("\n").map(JSON.parse);
    const diagrams = units.filter((unit) => unit.type === "diagram");
    for (const [index, diagram] of diagrams.entries()) {
      const graph = diagram.body.match(/```mermaid\n([\s\S]*?)\n```/)?.[1];
      assert.ok(graph);
      const svg = await page.evaluate(async ({ graph, index }) => {
        await window.validator.parse(graph);
        return (await window.validator.render(`graph${index}`, graph)).svg;
      }, { graph, index });
      assert.ok(svg.includes("<svg"));
      await writeFile(`${file}.diagram-${index}.svg`, svg);
    }
    console.log(JSON.stringify({ file, parsedAndRendered: diagrams.length, result: "PASS" }));
  }
} finally { await browser?.close(); await new Promise((resolve) => server.close(resolve)); }
