// Names of tables in a workbook of several sheets, in the real application: a
// second "Table1" used to change the numbers of the formulas that read the first.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("a table name belongs to one table of the workbook, and formulas keep reading their own", async (t) => {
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
    const one = state.model.sheets[0].name;
    const attempt = (ops) => { try { operations.applyOps(ops); return ""; } catch (error) { return String(error?.message || error); } };
    const table = (sheetName, amount, extra = {}, left = 1) => [
      { type: "setRange", sheetName, top: 1, left, bottom: 3, right: left + 1, values: [["区分", "金額"], ["A", amount], ["B", amount]] },
      { type: "createTable", sheetName, top: 1, left, bottom: 3, right: left + 1, hasHeaders: true, ...extra },
    ];
    const formula = (sheetName, row, value) => ({ type: "setCell", sheetName, row, col: 2, value });
    const value = (sheet, row) => { const cell = state.hf.getCellValue({ sheet, row: row - 1, col: 1 }); return typeof cell === "object" && cell ? cell.value : cell; };
    const names = () => state.model.sheets.map((sheet) => (sheet.tables || []).map((item) => item.displayName || item.name));
    const seen = {};

    seen.first = attempt([...table(one, 1, { name: "Table1" }), formula(one, 6, "=SUM(Table1[金額])"),
      { type: "addSheet", name: "S2" }, { type: "addSheet", name: "S3" }, { type: "addSheet", name: "S4" }]);
    seen.taken = attempt(table("S2", 100, { name: "table1" }));
    seen.afterTaken = [value(0, 6), names()[1]];
    seen.unnamed = attempt(table("S2", 100));
    seen.sameSheet = attempt(table("S2", 100, { name: "Table2" }, 5));
    seen.scripts = [attempt(table("S3", 10, { name: "売上Table" })), attempt(table("S4", 20, { name: "集計Table" })),
      attempt([formula("S4", 6, "=SUM(売上Table[金額])"), formula("S4", 7, "=SUM(集計Table[金額])")])];
    seen.names = names();
    seen.sums = [value(0, 6), value(3, 6), value(3, 7)];

    // A workbook of an earlier version, with one name on two sheets.
    for (const index of [1, 2]) state.model.sheets[index].tables[0].name = state.model.sheets[index].tables[0].displayName = "Table1";
    seen.older = attempt([formula("S2", 6, "=SUM(Table1[金額])"), formula("S3", 6, "=SUM(Table1[金額])"), formula("S4", 8, "=SUM(Table1[金額])"),
      formula("S4", 9, "=SUM(S3!Table1[金額])"), formula(one, 7, "=SUM(Table1[金額])")]);
    seen.olderSums = [value(0, 7), value(1, 6), value(2, 6), value(3, 8), value(3, 9)];
    return seen;
  });

  assert.equal(seen.first, "");
  assert.match(seen.taken, /「table1」.*「[^」]+」のテーブル.*別の名前/);
  assert.deepEqual(seen.afterTaken, [2, []]);
  assert.equal(seen.unnamed, "");
  assert.match(seen.sameSheet, /「Table2」.*「S2」/);
  assert.deepEqual(seen.scripts, ["", "", ""]);
  assert.deepEqual(seen.names, [["Table1"], ["Table2"], ["売上Table"], ["集計Table"]]);
  assert.deepEqual(seen.sums, [2, 20, 40]);
  assert.equal(seen.older, "");
  assert.deepEqual(seen.olderSums, [2, 200, 20, 2, 20]);
});
