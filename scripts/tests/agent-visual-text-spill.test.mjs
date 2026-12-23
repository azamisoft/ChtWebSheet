// The picture of a sheet that the Agent's display check looks at, in the real
// application. Text longer than its cell runs on over the empty cells to its
// right; a hosted review of 2026-12-23 failed a correct sheet as "clipped"
// because the picture ended 8 px after the last used column and cut that text.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("the display-check picture reaches as far as text that runs on over empty cells", async (t) => {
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
    const columnWidth = (col) => sheet().columns[col - 1].width;
    // Where the ink of a picture ends: the last column that holds a dark pixel.
    const ink = async (image) => {
      const element = new Image();
      element.src = image.dataUrl;
      await element.decode();
      const canvas = document.createElement("canvas");
      canvas.width = element.naturalWidth; canvas.height = element.naturalHeight;
      const context = canvas.getContext("2d");
      context.drawImage(element, 0, 0);
      const { data } = context.getImageData(0, 0, canvas.width, canvas.height);
      let right = -1;
      for (let y = 0; y < canvas.height; y += 1) for (let x = canvas.width - 1; x > right; x -= 1) {
        const at = (y * canvas.width + x) * 4;
        if (data[at + 3] > 0 && data[at] + data[at + 1] + data[at + 2] < 300) { right = x; break; }
      }
      return { width: canvas.width, height: canvas.height, right };
    };
    const shot = async (focus = null) => {
      const [image] = await operations.captureVisualEvidence([sheetName], focus);
      return { ...(await ink(image)), declared: image.width, focusBounds: image.cellFocus?.bounds || null };
    };
    const long = "確定した補足です。あとで書き直しません。";
    const seen = { column: columnWidth(1) };
    // The live case: short notes in column A, nothing to their right.
    operations.applyOps([
      { type: "setCell", sheetName, row: 1, col: 1, value: "書き直しの確認" },
      { type: "setCell", sheetName, row: 3, col: 1, value: long },
    ]);
    seen.free = await shot();
    // The picture of one cell (a single-cell change) holds its text as well.
    seen.focus = await shot({ sheetName, row: 3, col: 1, value: long });
    // A value in the next cell stops the text there, on screen and in the picture.
    operations.applyOps([
      { type: "setCell", sheetName, row: 1, col: 2, value: "x" },
      { type: "setCell", sheetName, row: 3, col: 2, value: "y" },
    ]);
    seen.blocked = await shot();
    seen.columns = columnWidth(1) + columnWidth(2);
    return seen;
  });

  // Text that runs on is in the picture to its end, with room after it.
  assert.equal(seen.free.width, seen.free.declared);
  assert.ok(seen.free.width > seen.column + 8, `the picture stops at the used column: ${JSON.stringify(seen.free)}`);
  assert.ok(seen.free.right > seen.column, `no text past the used column: ${JSON.stringify(seen.free)}`);
  assert.ok(seen.free.right < seen.free.width - 4, `the text is cut at the edge of the picture: ${JSON.stringify(seen.free)}`);
  // The picture of one cell may be drawn enlarged; its cell keeps its place and size in it.
  const scale = seen.focus.focusBounds.width / seen.column;
  assert.ok([1, 2].includes(scale), `the cell is not at its own size: ${JSON.stringify(seen.focus)}`);
  assert.ok(seen.focus.width > (seen.column + 24) * scale, `the cell picture stops at the cell: ${JSON.stringify(seen.focus)}`);
  assert.ok(seen.focus.right < seen.focus.width - 4 * scale, `the text is cut at the edge of the cell picture: ${JSON.stringify(seen.focus)}`);
  // Text that a filled neighbour stops adds nothing: the picture is the used range and its border.
  assert.equal(seen.blocked.width, seen.columns + 8);
});
