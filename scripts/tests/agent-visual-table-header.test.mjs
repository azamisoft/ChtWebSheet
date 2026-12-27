// The Agent's display check and a table header that its column cuts, in the real
// application. On 2026-12-27 the Agent added the column 「備考」 where the sheet
// had a gap 33 px wide: the filter button covered half of the header, and the
// check passed.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("a table header cut beside its filter button is a finding of the display check", async (t) => {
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
    const sheetName = state.model.sheets[0].name;
    const issues = async (options = null) => {
      const [image] = await operations.captureVisualEvidence([sheetName], null, options);
      return image.textLayout.issues.map(({ kind, name, text, width, requiredWidth }) => ({ kind, name, text, width, requiredWidth }));
    };
    operations.applyOps([
      { type: "setRange", sheetName, top: 1, left: 1, bottom: 3, right: 3, values: [["受注番号", "顧客区分", "金額"], ["A-1", "法人", 100], ["A-2", "個人", 200]] },
      { type: "createTable", sheetName, top: 1, left: 1, bottom: 3, right: 3, hasHeaders: true, name: "受注表" },
      { type: "setColumnWidth", sheetName, range: "A:C", width: 110 },
      { type: "setColumnWidth", sheetName, range: "D:D", width: 33 },
      // Text of a cell that is no header runs on or is cut as in any sheet.
      { type: "setRange", sheetName, top: 6, left: 4, bottom: 6, right: 5, values: [["長い説明の文章です", "次"]] },
    ]);
    const seen = { fits: await issues() };
    operations.applyOps([
      { type: "setRange", sheetName, top: 1, left: 4, bottom: 2, right: 4, values: [["備考"], ["至急"]] },
      { type: "createTable", sheetName, top: 1, left: 1, bottom: 3, right: 4, hasHeaders: true, name: "受注表" },
    ]);
    seen.cut = await issues();
    const before = operations.captureTaskWorkbook();
    operations.applyOps([{ type: "setCell", sheetName, row: 3, col: 4, value: "済" }]);
    seen.earlier = await issues({ baseline: before });
    operations.applyOps([{ type: "setColumnWidth", sheetName, range: "D:D", width: seen.cut[0]?.requiredWidth || 33 }]);
    seen.widened = await issues();
    operations.applyOps([
      { type: "setColumnWidth", sheetName, range: "D:D", width: 40 },
      { type: "setStyle", sheetName, range: "D1", style: { wrapText: true } },
      { type: "setRowHeight", sheetName, row: 1, height: 60 },
    ]);
    seen.wrapped = await issues();
    return seen;
  });

  assert.deepEqual(seen.fits, []);
  assert.equal(seen.cut.length, 1);
  assert.deepEqual([seen.cut[0].kind, seen.cut[0].name, seen.cut[0].text, seen.cut[0].width], ["cell", "R1C4", "備考", 33]);
  assert.ok(seen.cut[0].requiredWidth > 45 && seen.cut[0].requiredWidth < 80, String(seen.cut[0].requiredWidth));
  assert.deepEqual(seen.earlier, []);
  assert.deepEqual(seen.widened, []);
  assert.deepEqual(seen.wrapped, []);
});
