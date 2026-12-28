// After the open sheet is deleted nothing is selected, and the formula bar shows no
// cell's text. It kept the text of the deleted sheet (seen on 2026-12-28).
import assert from "node:assert/strict";
import { test } from "node:test";
import { chromium } from "@playwright/test";
import { preview } from "vite";

test("the formula bar forgets a deleted sheet", async (t) => {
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

  const bar = page.locator("#formulaInput");
  const names = () => page.evaluate(() => window.ChtWebSheetAgentRuntime.state.model.sheets.map((sheet) => sheet.name));
  const apply = (ops) => page.evaluate((list) => { window.ChtWebSheetAgentRuntime.operations.applyOps(list); }, ops);
  const addSheet = async () => {
    await apply([
      { type: "addSheet", name: "消す" },
      { type: "setCell", sheetName: "消す", cell: "A1", value: "消した表の値" },
      { type: "activateSheet", sheetName: "消す" },
      { type: "selectRange", sheetName: "消す", range: "A1" },
    ]);
    await page.waitForFunction(() => document.querySelector("#formulaInput").value === "消した表の値");
  };

  await addSheet();
  await apply([{ type: "deleteSheet", sheetName: "消す" }]);
  assert.equal((await names()).includes("消す"), false);
  assert.equal(await bar.inputValue(), "", "deleted by the Agent");

  await addSheet();
  await page.locator(".sheet-tab.is-active").click({ button: "right" });
  await page.getByRole("menuitem", { name: /^削除/ }).click();
  await page.locator('[data-message-box-result="delete"]').click();
  await page.waitForFunction(() => !window.ChtWebSheetAgentRuntime.state.model.sheets.some((sheet) => sheet.name === "消す"));
  assert.equal(await bar.inputValue(), "", "deleted from the tab");

  // A cell chosen afterwards is shown and can be edited again.
  await apply([{ type: "setCell", cell: "B2", value: "残る値" }, { type: "selectRange", range: "B2" }]);
  assert.equal(await bar.inputValue(), "残る値");
  assert.equal(await bar.isDisabled(), false);
});
