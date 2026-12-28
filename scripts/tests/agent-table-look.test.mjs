// A range that gets a look and then becomes a table keeps that look. In a design
// document generated on 2026-12-28 chapter 3 styled its header before createTable
// and chapter 4 after it: one table came out white on blue, the other light blue.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("createTable keeps a look that was written before it", async (t) => {
  const server = await preview({
    logLevel: "error",
    preview: { host: "127.0.0.1", port: 0 },
    build: { outDir: process.env.CWS_DIST_DIR || "dist" },
  });
  t.after(() => server.close());
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  const origin = `http://127.0.0.1:${server.httpServer.address().port}`;
  await page.route(/^https?:/, (route) =>
    new URL(route.request().url()).origin === origin ? route.continue() : route.abort());
  await page.goto(origin);
  await page.waitForFunction(() => window.ChtWebSheetAgentRuntime?.state?.model?.sheets?.length > 0);

  const seen = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0], sheetName = sheet().name;
    const values = [["機能ID", "機能名"], ["F010", "入荷登録"], ["F020", "在庫照会"], ["F030", "受注引当"]];
    const at = (top) => ({
      write: { type: "setRange", sheetName, top, left: 1, bottom: top + 3, right: 2, values },
      table: { type: "createTable", sheetName, top, left: 1, bottom: top + 3, right: 2, hasHeaders: true, name: `T${top}` },
      head: { type: "setStyle", sheetName, top, left: 1, bottom: top, right: 2, style: { backgroundColor: "#ddebf7", color: "#1f3864", fontWeight: "700" } },
    });
    const look = (top) => [0, 1, 2, 3].map((n) => {
      const cell = sheet().cells[`${top + n}:1`] || {};
      return [cell.css?.backgroundColor || "", cell.css?.color || "", cell.css?.fontWeight || "", cell.borders?.top?.color || "", cell.borders?.top?.style || ""].join(" ").toLowerCase();
    });
    const a = at(1), b = at(11), c = at(21), d = at(31), e = at(41);
    operations.applyOps([a.write, a.head, a.table]);
    operations.applyOps([b.write, b.table, b.head]);
    operations.applyOps([c.write, c.table]);
    operations.applyOps([d.write, { ...d.head, style: { backgroundColor: "#ffffff", color: "#000000" } }, d.table]);
    operations.applyOps([e.write, { ...e.head, top: 42, bottom: 44, style: { backgroundColor: "#fff2cc" } },
      { type: "setBorders", sheetName, range: "A41:B44", preset: "all" }, e.table]);
    return { before: look(1), after: look(11), plain: look(21), white: look(31), rows: look(41) };
  });

  assert.deepEqual(seen.before, seen.after, "the order of setStyle and createTable makes no difference");
  assert.match(seen.before[0], /^#ddebf7 #1f3864 700/);
  assert.match(seen.before[2], /^#d9eaf7 /, "the rest gets the look of a table");
  assert.match(seen.plain[0], /^#4472c4 #ffffff 700 #9cc2e5/);
  assert.match(seen.plain[2], /^#d9eaf7 /);
  assert.match(seen.white[0], /^#4472c4 #ffffff 700/, "a white ground is no look of a header");
  assert.match(seen.rows[0], /^#4472c4 #ffffff 700 #000000/, "borders written before stay");
  assert.deepEqual(seen.rows.slice(1).map((row) => row.split(" ")[0]), ["#fff2cc", "#fff2cc", "#fff2cc"], "rows with a fill of their own are not banded");
});
