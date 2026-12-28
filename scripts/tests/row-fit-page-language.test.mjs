// A row is fitted to the lines the sheet really draws. The width of Japanese text
// depends on the language of the canvas, and a canvas outside the page had none:
// a paragraph of three lines got a row of two and its last line was cut (seen on
// 2026-12-28 in a browser without a Japanese system language).
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("a row is as high as the lines the sheet draws", async (t) => {
  const server = await preview({
    logLevel: "error",
    preview: { host: "127.0.0.1", port: 0 },
    build: { outDir: process.env.CWS_DIST_DIR || "dist" },
  });
  t.after(() => server.close());
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage({ locale: "en-US" });
  const origin = `http://127.0.0.1:${server.httpServer.address().port}`;
  await page.route(/^https?:/, (route) =>
    new URL(route.request().url()).origin === origin ? route.continue() : route.abort());
  await page.addInitScript(() => {
    window.drawn = [];
    const fillText = CanvasRenderingContext2D.prototype.fillText;
    CanvasRenderingContext2D.prototype.fillText = function (text, x, y, ...rest) {
      window.drawn.push([String(text), y]);
      return fillText.call(this, text, x, y, ...rest);
    };
  });
  await page.goto(origin);
  await page.waitForFunction(() => window.ChtWebSheetAgentRuntime?.state?.model?.sheets?.length > 0);

  const seen = await page.evaluate(() => {
    const { operations, state } = window.ChtWebSheetAgentRuntime;
    const sheet = () => state.model.sheets[0], sheetName = sheet().name;
    const value = "在庫管理システムは、受注から出荷までの在庫情報を一元管理し、効率的な在庫引当と出荷処理を支援するシステムです。これにより在庫の適正化管理と出荷リードタイムの短縮を実現します。";
    operations.applyOps([
      { type: "setCell", sheetName, row: 1, col: 1, value },
      { type: "setStyle", sheetName, top: 1, left: 1, bottom: 1, right: 1, style: { wrapText: true } },
    ]);
    const out = [];
    for (let width = 300; width <= 560; width += 20) {
      operations.applyOps([{ type: "setColumnWidth", sheetName, left: 1, right: 1, width }]);
      window.drawn = [];
      operations.applyOps([{ type: "autoFitRows", sheetName, top: 1, bottom: 1 }]);
      const lines = new Set(window.drawn.filter(([text]) => text && value.includes(text) && text.length > 1).map(([text]) => text));
      out.push({ width, height: sheet().rows[0].height, lines: lines.size });
    }
    return out;
  });
  for (const { width, height, lines } of seen) {
    assert.ok(lines >= 2, `${width}: ${lines} lines drawn`);
    assert.equal(Math.round((height - 4) / 15.47), lines, `${width}: a row of ${height} for ${lines} lines`);
  }
});
