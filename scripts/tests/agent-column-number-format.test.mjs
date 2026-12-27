// Numbers the Agent writes into a column that has numbers look like those, in
// the real application. A live run of 2026-12-28 ended with "¥64,000" below
// "250000", because the heading 金額 alone decided.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("a number written into a column follows the numbers it has, and its heading only when it has none", async (t) => {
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

  const written = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheetName = state.model.sheets[0].name;
    const result = {};
    // Each case: the column under 金額, then one cell and what is typed there.
    const cases = {
      emptyColumn: [[], 2, "64,000"],
      writtenOver: [[250000, 18500], 2, "300,000"],
      below: [[250000, 18500], 4, "64,000"],
      above: [["", 18500], 2, "64,000"],
      percent: [[], 2, "12%"],
      percentBelow: [["10.0%", "8.5%"], 4, "12%"],
    };
    Object.entries(cases).forEach(([name, [column, row, value]], index) => {
      const col = index + 1;
      operations.applyOps([
        { type: "setRange", sheetName, top: 1, left: col, bottom: column.length + 1, right: col, values: [["金額"], ...column.map((item) => [item])] },
        { type: "setCell", sheetName, row, col, value },
      ]);
      const cell = state.model.sheets[0].cells[`${row}:${col}`];
      result[name] = [cell.raw, cell.numFmt || ""];
    });
    return result;
  });

  assert.deepEqual(written, {
    emptyColumn: [64000, "¥#,##0"],
    writtenOver: [300000, ""],
    below: [64000, ""],
    above: [64000, ""],
    percent: [0.12, "0%"],
    percentBelow: [0.12, "0.0%"],
  });
});
