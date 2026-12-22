// The pause between two Agent operations, in the built application: a page
// nobody sees must not be paced by its timers, which a browser slows down to
// one a second and later one a minute. The browser's own slowing cannot be
// switched on here, so the page is told that it is hidden the way a browser
// tells it; what a slowed timer costs is measured on the live site instead.
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("a batch of Agent operations is animated in a page that is seen and not held back in a hidden one", async (t) => {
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
    const show = (visibility) => {
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => visibility });
      document.dispatchEvent(new Event("visibilitychange"));
    };
    const batch = async (count, during) => {
      const ops = Array.from({ length: count }, (_item, index) => ({ type: "setCell", sheetName, row: index + 1, col: 1, value: `v${index + 1}` }));
      const started = performance.now();
      const stamps = [];
      if (during) window.setTimeout(during, 450);
      const shown = await operations.previewOpsProgressively(ops, { stepDelayMs: 300, onProgress: () => stamps.push(performance.now() - started) });
      const elapsed = performance.now() - started;
      const written = Object.keys(state.model.sheets[0].cells).length;
      operations.clearPreview({ restore: true, quiet: true });
      return { elapsed, written, stamps, previewId: shown.previewId, left: Object.keys(state.model.sheets[0].cells).length };
    };
    const result = {};
    result.visible = await batch(4);
    show("hidden");
    result.hidden = await batch(60);
    show("visible");
    // The page is hidden while the second pause of a long batch is running.
    result.leaving = await batch(30, () => show("hidden"));
    show("visible");
    result.back = await batch(3);
    return result;
  });

  assert.equal(seen.visible.written, 4);
  assert.ok(seen.visible.elapsed >= 880, `Three pauses of 300 ms are kept in a page that is seen (${Math.round(seen.visible.elapsed)} ms)`);
  // Sixty operations with 59 pauses are 17.7 s when a timer paces them.
  assert.equal(seen.hidden.written, 60);
  assert.ok(seen.hidden.elapsed < 6000, `A hidden page applies the batch without the pauses (${Math.round(seen.hidden.elapsed)} ms)`);
  // 8.7 s when seen throughout; the page was hidden after about 450 ms.
  assert.equal(seen.leaving.written, 30);
  assert.ok(seen.leaving.elapsed < 5000, `A batch that is running is not held back once the page is hidden (${Math.round(seen.leaving.elapsed)} ms)`);
  assert.ok(seen.leaving.stamps[1] >= 280, "It was animated while the page was seen");
  assert.equal(seen.back.written, 3);
  assert.ok(seen.back.elapsed >= 580, `The pauses are back when the page is seen again (${Math.round(seen.back.elapsed)} ms)`);
  for (const run of Object.values(seen)) assert.equal(run.left, 0, "The preview of every batch was taken back");
});
