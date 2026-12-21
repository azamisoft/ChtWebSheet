// The Agent's operations on an existing table, in the real application: the
// operations of a saved live run that the workbook used to refuse.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("the Agent enlarges an existing table by naming it with a range that contains it", async (t) => {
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

  const seen = await page.evaluate(async () => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0];
    const sheetName = sheet().name;
    const table = (extra) => ({ type: "createTable", sheetName, top: 1, left: 1, bottom: 4, right: 3, hasHeaders: true, name: "SalesTable", ...extra });
    const cell = (row, col) => sheet().cells[`${row}:${col}`] || {};
    const look = () => ({
      tables: sheet().tables.map((item) => ({ name: item.displayName || item.name, range: [item.range.top, item.range.left, item.range.bottom, item.range.right],
        columns: (item.columns || []).map((column) => column.name), filter: item.autoFilterState ? [item.autoFilterState.range.bottom, item.autoFilterState.range.right] : null })),
      b3: cell(3, 2).raw, b3Type: typeof cell(3, 2).raw, d3: cell(3, 4).formula || cell(3, 4).raw, d1: cell(1, 4).raw,
      d1Fill: cell(1, 4).css?.backgroundColor || "", c1Fill: cell(1, 3).css?.backgroundColor || "", d2Format: cell(2, 4).numFmt || "",
    });
    const refusal = (apply) => { try { apply(); return ""; } catch (error) { return String(error?.message || error); } };
    const seen = {};
    // The table as the first live run made it.
    operations.applyOps([
      { type: "setRange", sheetName, top: 1, left: 1, bottom: 4, right: 3, values: [["商品", "数量", "单价"], ["苹果", "10", "3.5"], ["香蕉", "20", "2"], ["橙子", "15", "4"]] },
      table({}),
    ]);
    seen.created = look();
    seen.otherName = refusal(() => operations.applyOps([table({ name: "Other", right: 4 })]));
    seen.moved = refusal(() => operations.applyOps([table({ top: 2, bottom: 5, right: 4 })]));
    seen.same = refusal(() => operations.applyOps([table({})]));
    seen.afterRefusals = look();
    // The second live run: an edit and a new column, then the table over them.
    const first = await operations.previewOpsProgressively([
      { type: "setCell", sheetName, row: 3, col: 2, value: "25" },
      { type: "setRange", sheetName, top: 1, left: 4, bottom: 4, right: 4, values: [["金额"], ["=B2*C2"], ["=B3*C3"], ["=B4*C4"]] },
      { type: "setNumberFormat", sheetName, top: 2, left: 4, bottom: 4, right: 4, numberFormat: "#,##0.00" },
    ], { stepDelayMs: 0 });
    seen.beforeExtension = look();
    await operations.appendPreviewOpsProgressively([table({ right: 4 })], { stepDelayMs: 0 });
    seen.extended = look();
    operations.commitPreview(first.previewId, { expectedOpsCount: 4 });
    seen.committed = look();
    // A further row, added the same way.
    operations.applyOps([
      { type: "setRange", sheetName, top: 5, left: 1, bottom: 5, right: 3, values: [["葡萄", "5", "8"]] },
      table({ bottom: 5, right: 4 }),
    ]);
    seen.grown = look();
    seen.d5 = cell(5, 4).formula || "";
    return seen;
  });

  // A table the Agent creates names its columns from the header cells when they are first needed.
  assert.deepEqual(seen.created.tables, [{ name: "SalesTable", range: [1, 1, 4, 3], columns: [], filter: [4, 3] }]);
  // A table over another table is still refused, and the refusal says what is accepted.
  for (const key of ["otherName", "moved"]) {
    assert.match(seen[key], /既存のテーブル「SalesTable」（A1:C4）と重なっています。既存のテーブルを広げるには/, key);
  }
  assert.match(seen.same, /既にテーブル「SalesTable」（A1:C4）です/);
  assert.deepEqual(seen.afterRefusals.tables, seen.created.tables, "A refused table changes nothing");
  // Typed input: the Agent's "25" is the number 25, as if the user had typed it.
  assert.equal(seen.beforeExtension.b3, 25); assert.equal(seen.beforeExtension.b3Type, "number");
  assert.deepEqual(seen.beforeExtension.tables[0].range, [1, 1, 4, 3], "Cells written beside a table do not join it on their own");
  const extended = { name: "SalesTable", range: [1, 1, 4, 4], columns: ["商品", "数量", "单价", "金额"], filter: [4, 4] };
  assert.deepEqual(seen.extended.tables, [extended]);
  assert.equal(seen.extended.d1, "金额"); assert.equal(seen.extended.d3, "=B3*C3");
  assert.ok(seen.extended.c1Fill && seen.extended.d1Fill === seen.extended.c1Fill, "The new column looks like the table");
  assert.equal(seen.extended.d2Format, "#,##0.00", "A number format chosen for a new cell survives the extension");
  assert.deepEqual(seen.committed.tables, [extended]);
  assert.deepEqual(seen.grown.tables, [{ ...extended, range: [1, 1, 5, 4], filter: [5, 4] }]);
  assert.match(seen.d5, /^=B5\*C5$/i, "A new row takes the formula of the calculated column");
});
